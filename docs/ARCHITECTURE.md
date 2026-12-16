# ADR 001: nativer lokaler COM-Diagnoseserver mit .NET 10

Status: implementierter Diagnosepfad, reale EMS-Kompatibilität offen.

Ab 0.1.30 löst ConversionSettings.ResolveAllowedInputDirectories den erlaubten Eingabebaum
ohne globalen Benutzer-/Sitzungscache auf. Standardvorlage ist `%TEMP%\EMS`. Ausschließlich für
diese und die alte Vorlage `%LOCALAPPDATA%\Temp\EMS` gelten beide expandierten EMS-Unterordner.
Benutzerdefinierte Pfade erhalten keinen automatischen Fallback. Die Vorlagen werden ohne Beachtung
der Groß-/Kleinschreibung und mit normalisierten Schrägstrichen verglichen; aufgelöste Roots werden
ohne Duplikate zurückgegeben. Converter prüft weiterhin normalisierte absolute Pfade mit
Verzeichnisgrenze, lokale Laufwerke, .html, keine UNC-/Gerätepfade, ADS oder Reparsepunkte.
COM.Refresh.Input protokolliert vor Konvertierung Source, Roots und TEMP; Pfadfehler nennen Source
und Roots. Der Benutzertrace von 16.12.2026 belegt den Pfadabbruch, aber noch nicht den tatsächlichen
Quelldateiordner. Die Terminalserver-TEMP-Abweichung wird deshalb zunächst als Ursache vermutet.

Ab 0.1.29 ist der Apphost als WinExe/Windows-GUI-Subsystem gebaut. Damit legt Windows beim
COM-Start kein sichtbares Terminal an. NativeConsole.Prepare läuft vor der ersten Console-Nutzung:
Embedding-Argumente verhindern jedes AttachConsole/AllocConsole. Manuelle CLI-Aufrufe verwenden
AttachConsole(ATTACH_PARENT_PROCESS), nötigenfalls AllocConsole. Geerbte Datei-/Pipe-Handles werden
vorher erfasst und danach wiederhergestellt, damit Umleitungen weiterhin funktionieren.
COM.Activation enthält consoleAttached als Laufzeitnachweis. Ein einfaches ShowWindow würde
bei Windows Terminal/ConPTY nicht zuverlässig den Terminal-Tab verhindern und wird nicht verwendet.
Quellen: [AttachConsole](https://learn.microsoft.com/en-us/windows/console/attachconsole),
[GetStdHandle und Subsystem](https://learn.microsoft.com/en-us/windows/console/getstdhandle).

Ab 0.1.28 ist auf ausdrücklichen Benutzerwunsch auch ein Administratortoken für den Export erlaubt.
ValidateHostMode erlaubt Activation unabhängig vom Erhöhungszustand. TextRefreshExporter und
LibreOfficeLauncher blockieren erhöhte Konten nicht mehr. Process.Start verwendet weiter
UseShellExecute=false ohne runas/andere Anmeldedaten: Calc übernimmt den Aufrufkontext.
Calc.Start protokolliert SID, Session-ID und elevated. Installation/Registrierung bleiben getrennte
Operationen; Diagnosemodi können weiterhin keinen Exporter aktivieren. Ein erhöhter Diagnosehost
benötigt weiterhin den expliziten Diagnose-Opt-in. Die früheren Administrator-Sperren sind damit ersetzt.

Ab 0.1.27 enthält der normale COM-Host einen begrenzten TEXT-Refresh-Exportpfad. Settings werden
explizit nur an normale Aktivierung und --serve übergeben. Run aktiviert den Exporter ausschließlich
im Modus Activation und nach der Modusprüfung. Diagnosemodi können diesen Pfad
nicht einschalten. Ein Excel-Exporthost meldet Version 16.0 als expliziten Kompatibilitätsvertrag;
das Produkt bleibt Version 0.1.27. Eigene Testhosts ohne Exportsettings behalten die Produktversion.
Refresh-DISPID 0x589 wird nur auf QueryTable angeboten; optionaler BackgroundQuery hat Parameter-ID 0.
Für den lokalen Textimport erfolgt die Konvertierung synchron, ohne Hintergrundthread oder SQL.
Erfolg liefert VT_BOOL True erst nach abgeschlossener Konvertierung und gegebenenfalls Calc-Start.
Ohne Exporter liefert Refresh E_NOTIMPL. Ungültige Formate liefern ebenfalls E_NOTIMPL;
Datei-/Konvertierungs-/Calc-Fehler Excel-Fehler 0x800A03EC und ein Log mit dem konkreten Grund.

TextRefreshExporter klont ConversionSettings je Aufruf und übernimmt Text-/General-Spaltentypen,
Header und AutoFitColumns. Die vorhandenen Dateigrenzen, BOM-/XML-Prüfung, exklusives Lesen und
atomische Ausgabe gelten unverändert. General prüft zuerst deutsche Datumsformate, danach
de-DE-Dezimalzahlen; andere Inhalte bleiben Text. Keine Formeln werden ausgeführt. Der native
Workbook-Zustand speichert den letzten fertigen Ausgabepfad. Visible=True öffnet noch ungeöffnete
Exporte derselben Application genau einmal, sofern OpenAfterConversion aktiv ist.

Terminalserver: Registrierung ausschließlich einmalig HKLM/Registry32; Dateien geschützt in
Program Files (x86), globale Registry-Backups unter ProgramData. COM läuft als aufrufender Benutzer,
Ausgaben/Logs unter dessen LocalAppData; Calc wird ohne runas/anderen Account in derselben Sitzung
gestartet. Es gibt keinen Windows-Dienst oder globalen Exportzustand. Die Deskriptortabelle ist
gemeinsam unveränderlich, alle Query-/Workbook-Zustände sind instanzbezogen. Echte Mehrbenutzersitzungen
und DCOM-Aktivierung auf dem Zielserver bleiben Teil der Betriebsabnahme.
Refresh-Grundvertrag: [Microsoft QueryTable.Refresh](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.refresh).

Die Anwendung ist eine x86-.NET-10-EXE für Windows. .NET 10 wurde anhand der offiziellen
[Support Policy](https://dotnet.microsoft.com/en-us/platform/support/policy) als LTS gewählt.
Das SDK ist nach dem Update auf 10.0.405 mit `latestPatch` innerhalb der 10.0.4xx-Linie festgelegt.
Self-contained Publish vermeidet eine Runtime-Voraussetzung.
Keine Office-PIAs, Excel-Typbibliotheken oder Office-Laufzeitabhängigkeiten.

`Com/DiagnosticServer.cs` implementiert IUnknown, IClassFactory und IDispatch über explizite native
VTables und dauerhaft verwurzelte StdCall-Delegates. Die EXE initialisiert COM im STA, veröffentlicht
die Klassenfabrik mit `CoRegisterClassObject(CLSCTX_LOCAL_SERVER, REGCLS_MULTIPLEUSE)` und verarbeitet
Windows-Nachrichten. Der native Aufrufweg basiert auf dokumentierten Windows-APIs:

- [CoRegisterClassObject](https://learn.microsoft.com/en-us/windows/win32/api/combaseapi/nf-combaseapi-coregisterclassobject)
- [Registrierung einer laufenden EXE](https://learn.microsoft.com/en-us/windows/win32/com/registering-a-running-exe-server)
- [STA und Message Pump](https://learn.microsoft.com/en-us/windows/win32/com/single-threaded-apartments)
- [IDispatch](https://learn.microsoft.com/en-us/windows/win32/api/oaidl/nn-oaidl-idispatch)

IUnknown/IDispatch verwenden Windows-Standardmarshaling/Automation-Proxy, kein eigenes Wire-Protokoll.
Unbekannte IIDs erhalten E_NOINTERFACE. Dadurch kann Windows den Standardmarshaler verwenden, während
unbekannte Excel-VTable-Verträge ausdrücklich scheitern. Die x86-Test-EXE prüft den realen Prozessübergang
mit CoCreateInstance und direkten IDispatch-VTable-Aufrufen; bloßes `[ComVisible]` wird nicht verwendet.
Typinformationen: GetTypeInfoCount=0, GetTypeInfo=DISP_E_BADINDEX. Unbekannte Namen:
DISP_E_UNKNOWNNAME, unbekannte DISPIDs: DISP_E_MEMBERNOTFOUND. Nichtleere reservierte IID:
DISP_E_UNKNOWNINTERFACE. Aggregation wird abgelehnt.

Lebensdauer: getrennte Referenzzähler je Objekt und Fabrik, Server-Locks, Timer in der STA-Message-Pump,
Suspend vor dem Leerlaufende, Revoke und CoUninitialize vor Freigabe der VTables/Delegates.
Objektallokationen bleiben bis zum Serverende erhalten, um Rückrufe auf freigegebenen Speicher zu vermeiden.
Der Diagnoseserver ist für begrenzte Diagnoseversuche ausgelegt; ein dauerhaft belastbarer Exportserver
benötigt nach Festlegung der EMS-Objektverträge zusätzlich Ressourcen-/Lasttests.

Produktidentität: ProgID `o365ComWrapper.Diagnostic`, CLSID `{EB855E4D-55DC-4BB9-AD97-DAD1339A7F87}`.
Standardregistrierung betrifft nur diese Identität. Die explizite Testübernahme ändert die Zuordnung
`Excel.Application\CLSID` und den Standardwert der Excel-CLSID `LocalServer32`, ergänzt um eine
Besitzer-/Backup-ID am selben Schlüssel. Die ursprüngliche Excel-CLSID bleibt erhalten, weil EMS laut
Vorgaben genau sie anfordert. Weitere Office-Schlüssel bleiben unberührt. Keine Excel-Typbibliothek
wird registriert. Vorhandenes InprocServer32 oder benutzerspezifische Überschreibung blockieren die Installation.

`Registry/NativeRegistry.cs` kapselt native Reg*-APIs und explizite Hives/WOW64-Flags hinter
IRegistryStore. RegistryTransaction wird mit einem In-Memory-Store auf Fehlerpfade geprüft.
Backups sichern genau die geänderten Werte; bestehende Schlüssel und ACLs bleiben unangetastet.
Der Dienst verwendet HKCR nicht als Backupquelle. Administrative Operationen sind kurzlebig und starten
keinen Export. Ab 0.1.28 darf auch reguläre COM-Aktivierung im erhöhten Kontext exportieren. Ab 0.1.1 erlaubt
`--diagnose --allow-elevated-diagnostics` einen manuell gestarteten Administrator-Diagnosestub. Dieser Host
implementiert keine Excel-Exportfunktionen; der normale Embedding-Pfad akzeptiert den Schalter nicht.
Host-Modus und tatsächlicher Erhöhungszustand werden beim Aktivieren protokolliert. Das Diagnoseprofil
startet selbst kein UAC und verändert keine Registrierungswerte.

RegistrationCoordinator bildet den gesamten Installations-/Restore-Ablauf mit injizierbaren Stores und
verpflichtendem Audit ab. FileBackupRepository speichert Originalwerte dauerhaft mit Flush und Readback;
ein geschütztes `.active-<ziel>.json` hält die erste Originalbackup-ID vor jeder Registry-Mutation fest.
Damit bleibt ein Prozessabbruch vor dem Besitzer-Marker erkennbar. Updates sichern niemals einen erkannten
Wrapper-Zustand als Original. Nach Restore werden nur Journal und eigene ursprüngliche Ergänzungen entfernt;
die unveränderte Originalbackupdatei bleibt erhalten. Audit-/Verifikationsfehler nach Installation lösen Restore aus.

Die effektive Auflösung folgt der Zweigauswahl von
[HKCR-Merging](https://learn.microsoft.com/en-us/windows/win32/sysinfo/merged-view-of-hkey-classes-root),
statt fehlende Werte einzeln aus HKLM zu ergänzen. CurVer-Zyklen werden gemeldet. Bekannte TreatAs-/AppID-
Umleitungen blockieren die Übernahme. Ein separater, rein lesender x86-Client prüft die installierte Zuordnung.
Bei UAC-Kontowechsel bleibt die ursprüngliche SID erhalten; deren bereits geladenes Profil wird über
HKEY_USERS nur gelesen. Fremde Profile werden weder geladen noch beschrieben.

Install-Release.ps1 erstellt private administrative Staging-Verzeichnisse und Dateien mit explizitem
Administratoren-Eigentümer schon bei der Erstellung. Nur eine erfolgreich geprüfte Kopie erhält Benutzer-
Leserechte. Die ACL-erhaltende Erstellung basiert auf
[FileSystemAclExtensions](https://learn.microsoft.com/en-us/dotnet/api/system.io.filesystemaclextensions.create)
bzw. den entsprechenden .NET-Framework-APIs. Der privilegierte Installationslauf ist noch nicht geprüft.

Die Diagnose-Probe prüft zusätzlich SAFEARRAY/VARIANT, ausgelassene optionale Parameter und benannte Argumente
als Transport-/Logtest. Das liefert keine gemessenen EMS-Parameterverträge. Ein privater nativer Registry-Test
ist ausschließlich opt-in für einen isolierten Rechner implementiert; normale Tests ändern keine persistenten Hives.

Konvertierung ist von COM getrennt: strikter Streaming-Parser, erster Durchlauf für Schema/Endspalte,
zweiter Durchlauf für Breiten, dritter für Worksheet-XML. Exklusive Quelldateisperre über alle Durchläufe.
Speicherbedarf hängt von einer Zeile und den Spaltenbreiten ab, nicht von der gesamten Tabelle.
ZIP/XML-Erzeugung mit .NET-Systembibliotheken, Schema-/Paketvalidierung in Tests mit Open XML SDK.
Calc-Start besitzt keine fremden Prozesse und schließt keine bestehenden Dokumente.

## Unterstützter Excel-Vertrag

**Ab 0.1.26 gebündelte Textimportoptionen auf ausdrücklichen Benutzerwunsch.**
`DiagnosticServer.TextImport.cs` modelliert 18 wahrscheinliche Folgeoptionen, ohne auf einzelne
EMS-Traces zu warten. Die vollständige Liste und Diagnose-Initialwerte stehen in der dortigen
Deskriptortabelle. Private DISPIDs 0x7001..0x7012 werden ausschließlich über GetIDsOfNames verwendet.
Jede QueryTable hält einen eigenen Zustand; unbekannte Namen und andere Objekttypen bleiben abgelehnt.
Getter unterstützen 2/3, Setter ausschließlich PROPERTYPUT mit DISPID_PROPERTYPUT. Boolesche Werte
erfordern VT_BOOL 0/-1; Integer VT_I2/VT_I4. StartRow ist auf 1..32767 begrenzt, Platform diagnostisch
auf 1..65535 (Plattform-/Codepage-Kennung, noch keine Decoderprüfung), TextQualifier auf 1/2/-4142,
VisualLayout auf 1/2. Strings sind einzelne Zeichen oder leer; OtherDelimiter nutzt das erste Zeichen
eines höchstens 32768 Zeichen langen BSTR. NUL wird abgelehnt. Arrays akzeptieren eindimensionale
SAFEARRAYs mit I2/I4/VARIANT-Integern und 1..16384 Elementen: Spaltentypen 1..10, Breiten 1..32767.
Alle Optionen werden mit diagnosticOnly=true und imported=false geloggt. Kein Timer, Import oder
Dialog wird dadurch ausgelöst. Das sind Diagnoseverträge, keine vollständige Excel-Semantik.
Quellen: [Spaltentypen](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.textfilecolumndatatypes),
[Textqualifizierer](https://learn.microsoft.com/en-us/office/vba/api/excel.xltextqualifier),
[Startzeile](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.textfilestartrow),
[OtherDelimiter](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.textfileotherdelimiter).

**Ab 0.1.26 QueryTable.TextFileParseType als Diagnosezustand.** Im EMS-Lauf um 21:32 Uhr setzt EMS
RefreshPeriod=0 erfolgreich; anschließend scheitert die Namensauflösung von TextFileParseType.
Die Eigenschaft ist ausschließlich auf QueryTable verfügbar und nutzt einen eigenen Enumwert,
initial 1 (xlDelimited); alternativ ist 2 (xlFixedWidth) gültig. Getter liefern VT_I4;
PROPERTYPUT mit DISPID_PROPERTYPUT akzeptiert VT_I2/VT_I4 mit diesen Werten. Andere Typen liefern
DISP_E_TYPEMISMATCH samt Argumentindex; ungültige Enumwerte E_INVALIDARG.
Der Diagnose-DISPID ist 0x733. COM.QueryTable.TextFileParseType protokolliert den angeforderten
Integer. Nachbaroptionen bleiben unabhängig; Fehler und Quit verhalten sich wie bei RefreshStyle.
Es wird keine Textdatei eingelesen und kein Parser ausgeführt.
Grundvertrag: [Microsoft TextFileParseType](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.textfileparsetype),
[Enum und Initialwert](https://learn.microsoft.com/en-us/office/vba/api/excel.xltextparsingtype).

**Ab 0.1.25 QueryTable.RefreshPeriod als Diagnosezustand.** Im EMS-Lauf um 21:11 Uhr setzt EMS
AdjustColumnWidth=True erfolgreich; anschließend scheitert die Namensauflösung von RefreshPeriod.
Die Eigenschaft ist ausschließlich auf QueryTable verfügbar und nutzt einen eigenen Minutenwert,
diagnostisch initial 0. Getter liefern VT_I4; PROPERTYPUT mit DISPID_PROPERTYPUT akzeptiert
VT_I2/VT_I4 im Bereich 0 bis 32767. Andere Typen liefern DISP_E_TYPEMISMATCH samt Argumentindex;
Werte außerhalb des Bereichs E_INVALIDARG. Der Diagnose-DISPID ist 0x729.
COM.QueryTable.RefreshPeriod protokolliert den angeforderten Integer. Nachbaroptionen bleiben
unabhängig; Fehler und Quit verhalten sich wie bei RefreshStyle. Es wird kein Timer eingerichtet.
Grundvertrag und Wertebereich: [Microsoft RefreshPeriod](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.refreshperiod).

**Ab 0.1.24 QueryTable.AdjustColumnWidth als Diagnosezustand.** Im EMS-Lauf um 20:57 Uhr setzt EMS
SaveData=True erfolgreich; anschließend scheitert die Namensauflösung von AdjustColumnWidth.
Die Eigenschaft ist ausschließlich auf QueryTable verfügbar und nutzt einen eigenen Boolean,
initial True. Getter liefern VT_BOOL; PROPERTYPUT akzeptiert ausschließlich VT_BOOL mit
DISPID_PROPERTYPUT. Der Diagnose-DISPID ist 0x5CD. COM.QueryTable.AdjustColumnWidth protokolliert
den angeforderten Boolean. SaveData, SavePassword und weitere Optionen bleiben unabhängig;
Fehler und Quit verhalten sich wie bei den übrigen Boolean-Eigenschaften. Es werden keine
Spaltenbreiten angepasst und keine Dateien importiert oder geöffnet.
Grundvertrag und Initialwert: [Microsoft AdjustColumnWidth](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.adjustcolumnwidth).

**Ab 0.1.23 QueryTable.SaveData als Diagnosezustand.** Im EMS-Lauf um 20:28 Uhr setzt EMS
SavePassword=False erfolgreich; anschließend scheitert die Namensauflösung von SaveData.
Die Eigenschaft ist ausschließlich auf QueryTable verfügbar und nutzt einen eigenen Boolean,
diagnostisch initial False (keine Aussage über den Excel-Standard). Getter liefern VT_BOOL;
PROPERTYPUT akzeptiert ausschließlich VT_BOOL mit DISPID_PROPERTYPUT. Der Diagnose-DISPID ist 0x2B4.
COM.QueryTable.SaveData protokolliert den angeforderten Boolean. SavePassword und weitere Optionen
bleiben unabhängig; Fehler und Quit verhalten sich wie bei den übrigen Boolean-Eigenschaften.
Es werden keine Abfragedaten gespeichert und keine Dateien importiert oder geöffnet.
Grundvertrag: [Microsoft SaveData](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.savedata).

**Ab 0.1.22 QueryTable.SavePassword als Diagnosezustand.** Im EMS-Lauf um 20:04 Uhr setzt EMS
RefreshStyle=0 mit Flags 4, VT_I4 und DISPID_PROPERTYPUT erfolgreich; anschließend fehlt
`savepassword`. Der neue Member (DISPID 0x5C9) ist nur auf QueryTable verfügbar und startet im
Diagnosemodell mit False. Getter-Flags 2/3 ohne Argumente und Setter-Flag 4 mit einem benannten
VT_BOOL (0/-1) werden unterstützt. Der Zustand ist von RefreshStyle und den Boolean-Optionen getrennt.
COM.QueryTable.SavePassword protokolliert ausschließlich den angeforderten Boolean. Typ-/Argumentfehler
und METHOD/PROPERTYPUTREF bleiben abgelehnt; Quit sperrt die Eigenschaft. Es wird kein Dokument
gespeichert; die spätere Bedeutung für Verbindungsdaten beim Speichern ist noch nicht implementiert.
Grundvertrag: [Microsoft SavePassword](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.savepassword).

**Ab 0.1.21 QueryTable.RefreshStyle als Diagnosezustand.** Im EMS-Lauf um 19:40 Uhr setzt EMS
RefreshOnFileOpen=False mit Flags 4, VT_BOOL und DISPID_PROPERTYPUT erfolgreich; anschließend fehlt
`refreshstyle`. Der neue Member (DISPID 0x634) ist nur auf QueryTable verfügbar. Getter-Flags 2/3
ohne Argumente liefern VT_I4; Setter-Flag 4 mit einem benannten DISPID_PROPERTYPUT akzeptiert VT_I2
oder VT_I4 und die dokumentierten Werte 0=xlOverwriteCells, 1=xlInsertDeleteCells, 2=xlInsertEntireRows.
Der Diagnose-Initialwert ist 1. Andere Zahlen liefern E_INVALIDARG, andere Typen DISP_E_TYPEMISMATCH
samt Argumentindex; abgelehnte Setter verändern den Zustand nicht. Bool-Optionen bleiben unabhängig.
COM.QueryTable.RefreshStyle protokolliert den angeforderten Modus. Quit sperrt auch diese Eigenschaft.
Zeilen-/Zellverschiebung und Überschreiben beim tatsächlichen Import sind noch nicht implementiert.
Grundvertrag: [RefreshStyle](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.refreshstyle)
und [XlCellInsertionMode](https://learn.microsoft.com/en-us/office/vba/api/excel.xlcellinsertionmode).

**Ab 0.1.20 QueryTable.RefreshOnFileOpen als Diagnosezustand.** Im EMS-Lauf um 19:30 Uhr setzt
EMS PreserveFormatting=True mit Flags 4, VT_BOOL und DISPID_PROPERTYPUT erfolgreich; anschließend
fehlt `refreshonfileopen`. Der neue Member (DISPID 0x5C7) ist nur auf QueryTable verfügbar und
startet mit False. Getter-Flags 2/3 ohne Argumente und Setter-Flag 4 mit einem benannten VT_BOOL
(0/-1) werden unterstützt. Der Zustand ist von allen bisherigen QueryTable-Optionen getrennt.
COM.QueryTable.RefreshOnFileOpen protokolliert den angeforderten Boolean. Typ-/Argumentfehler und
METHOD/PROPERTYPUTREF bleiben abgelehnt; Quit sperrt die Eigenschaft. Es werden weder Timer noch
automatischer Refresh oder Dateiöffnung gestartet. Die spätere Anwendung beim Öffnen bleibt offen.
Grundvertrag: [Microsoft RefreshOnFileOpen](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.refreshonfileopen).

**Ab 0.1.19 QueryTable.PreserveFormatting als Diagnosezustand.** Im EMS-Lauf um 19:22 Uhr setzt
EMS FillAdjacentFormulas=False mit Flags 4, VT_BOOL und DISPID_PROPERTYPUT erfolgreich; anschließend
fehlt `preserveformatting`. Der neue Member (DISPID 0x5DC) ist nur auf QueryTable verfügbar und
startet mit True. Getter-Flags 2/3 ohne Argumente und Setter-Flag 4 mit einem benannten VT_BOOL
(0/-1) werden unterstützt. Der Zustand ist von FieldNames, RowNumbers, FillAdjacentFormulas und
Visible getrennt. COM.QueryTable.PreserveFormatting protokolliert den angeforderten Boolean.
Typ-/Argumentfehler und METHOD/PROPERTYPUTREF bleiben abgelehnt; Quit sperrt die Eigenschaft.
Formatübernahme und AutoFormat-Verhalten beim Refresh sind noch nicht implementiert.
Grundvertrag: [Microsoft PreserveFormatting](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.preserveformatting).

**Ab 0.1.18 QueryTable.FillAdjacentFormulas als Diagnosezustand.** Im EMS-Lauf um 19:08 Uhr
setzt EMS RowNumbers=False mit Flags 4, VT_BOOL und DISPID_PROPERTYPUT erfolgreich; anschließend
fehlt `filladjacentformulas`. Der neue Member (DISPID 0x632) ist nur auf QueryTable verfügbar und
startet im Diagnosemodell mit False. Getter-Flags 2/3 ohne Argumente und Setter-Flag 4 mit einem
benannten VT_BOOL (0/-1) werden unterstützt. Der Zustand ist von FieldNames, RowNumbers und Visible
getrennt; gemeinsame Boolean-Validierung und Fehlerbehandlung bleiben erhalten.
COM.QueryTable.FillAdjacentFormulas protokolliert den angeforderten Wert. Quit sperrt die Eigenschaft.
Die spätere Auswirkung auf Formeln neben einer importierten Tabelle ist noch nicht implementiert.
Grundvertrag: [Microsoft FillAdjacentFormulas](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.filladjacentformulas).

**Ab 0.1.17 QueryTable.RowNumbers als Diagnosezustand.** Im EMS-Lauf um 18:56 Uhr setzt EMS
FieldNames=True mit Flags 4, VT_BOOL und DISPID_PROPERTYPUT erfolgreich; anschließend fehlt
`rownumbers`. Der neue Member (DISPID 0x631) ist nur auf QueryTable verfügbar und startet im
Diagnosemodell mit False. Getter-Flags 2/3 benötigen keine Argumente; Setter-Flag 4 benötigt genau
einen benannten VT_BOOL (0/-1). Der Zustand ist von FieldNames, Visible und Name getrennt, nutzt aber
denselben Boolean-Dispatcher. COM.QueryTable.RowNumbers protokolliert den angeforderten Wert.
Typ-/Argumentfehler und METHOD/PROPERTYPUTREF bleiben abgelehnt; Quit sperrt auch RowNumbers.
Die spätere Wirkung auf eine zusätzliche Zeilennummern-Spalte muss beim Refresh noch umgesetzt werden.
Grundvertrag: [Microsoft RowNumbers](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.rownumbers).

**Ab 0.1.16 QueryTable.FieldNames als Diagnosezustand.** Im EMS-Lauf um 18:49 Uhr wird Name mit
Flags 4, VT_BSTR und DISPID_PROPERTYPUT erfolgreich auf einen neun Zeichen langen Wert gesetzt.
Anschließend fehlt `fieldnames`. Die neue Boolean-Eigenschaft (DISPID 0x630) ist nur auf QueryTable
verfügbar und startet mit True. Getter mit Flags 2/3 benötigen keine Argumente; Setter mit Flags 4
benötigen ein benanntes DISPID_PROPERTYPUT-Argument VT_BOOL mit 0/-1. Die Boolean-Validierung wird
mit Visible gemeinsam verwendet, die Zustände und Logereignisse bleiben pro Eigenschaft getrennt.
COM.QueryTable.FieldNames protokolliert den angeforderten Boolean. Falsche Typen samt Argumentindex,
Argumentzahl, reine Methoden- oder PROPERTYPUTREF-Zugriffe werden abgelehnt; Quit sperrt die Eigenschaft.
Der spätere Import muss die gespeicherte Einstellung noch anwenden.
Grundvertrag: [Microsoft FieldNames](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.fieldnames).

**Ab 0.1.15 QueryTable.Name.** Der EMS-Lauf um 18:41 Uhr bestätigt QueryTables.Add als METHOD
mit zwei Positionsargumenten: Range-IDispatch und BSTR in umgekehrter COM-Reihenfolge. Verbindungsart
ist TEXT, Quell-Dateiname die bekannte EMS-HTML-Datei, Destination A1, kein SQL. Als Nächstes fehlt
`name` auf dem QueryTable-Objekt. Der neue Member (DISPID 0x6E) ist nur auf QueryTable verfügbar.
Getter mit Flags 2/3 ohne Argumente liefern BSTR; Setter mit PROPERTYPUT, einem BSTR und benanntem
DISPID_PROPERTYPUT speichert den Namen pro Objekt. Der Diagnosevertrag begrenzt ihn auf 1–255
Zeichen ohne NUL, nicht ausschließlich Leerzeichen. Abgelehnte Setter verändern den Namen nicht.
Ein Standardname QueryTable plus fortlaufender Nummer wird pro Collection vergeben. Echte Excel-
Namensräume, Kollisionserkennung oder OLAP-Namensregeln werden damit noch nicht implementiert.
COM.QueryTable.Name protokolliert Länge und nur bei Werte-Opt-in den Inhalt. Quit sperrt auch Name.
Grundvertrag: [Microsoft QueryTable.Name](https://learn.microsoft.com/en-us/office/vba/api/excel.querytable.name).

**Ab 0.1.14 QueryTables.Add als Diagnose.** Der EMS-Lauf um 18:25 Uhr bestätigt QueryTables
und legt vor dem nächsten `add`-Namen erneut Range(A1) an. QueryTables.Add teilt den dynamisch
aufgelösten DISPID 0xB5 mit Workbooks.Add, besitzt jedoch eine eigene Argumentbindung:
Connection (BSTR), Destination (VT_DISPATCH auf ein eigenes Range-Objekt desselben Worksheet),
optional Sql (BSTR/VT_EMPTY/Missing). Positionsargumente werden aus umgekehrter COM-Reihenfolge
gebunden; benannte Parameter Connection/Destination/Sql verwenden IDs 0/1/2. Unbekannte oder doppelte
Parameter, fehlende Pflichtwerte und falsche Typen werden abgelehnt. Connection-/SQL-Strings sind auf
32.768 Zeichen ohne NUL begrenzt. Ein Ziel auf anderem Worksheet liefert 0x800A03EC.

Das eigene QueryTable-Objekt hält sowohl seine QueryTables-Collection als auch die Destination-Range
mit jeweils gültigen nativen Referenzen am Leben. Bei letzter Freigabe werden beide Abhängigkeiten
gelöst; keine Rückreferenz der Eltern erzeugt einen Zyklus. Application ist sein bislang einziger
unterstützter Member. Quit sperrt auch QueryTable. Connection und optionales SQL bleiben ausschließlich
Diagnosedaten; weder Verbindung noch Query wird ausgeführt. COM.QueryTables.Add protokolliert nur
erkannte Verbindungsart, bei TEXT den Quell-Dateinamen ohne Verzeichnisse, Objektbezüge und Zieladresse
sowie `diagnosticOnly=true`, `imported=false`. Vollständige Argumentwerte bleiben opt-in.
Grundvertrag: [Microsoft QueryTables.Add](https://learn.microsoft.com/en-us/office/vba/api/excel.querytables.add).

**Ab 0.1.13 Worksheet.QueryTables als Diagnose.** Der EMS-Lauf um 18:17 Uhr bestätigt Range.Select
mit Flags 1 ohne Argumente. Danach fragt EMS erneut ActiveSheet und dort `querytables` ab.
Der neue schreibgeschützte Member (DISPID 0x56A) akzeptiert PROPERTYGET oder METHOD|PROPERTYGET ohne
Argumente. Er liefert eine eigene QueryTables-Collection mit stabiler Identität pro Worksheet.
Das Worksheet hält lediglich einen schwachen Cache; eine lebende Collection hält das Worksheet,
das Workbook und dadurch die Application. Die Application-Eigenschaft der Sammlung liefert die
zugehörige Application. Quit sperrt auch diese Collection. COM.QueryTables protokolliert Objektbezüge.
Application und Range bieten den Member nicht an. Workbooks.Add wird insbesondere nicht auf
QueryTables wiederverwendet; Importmethoden der Sammlung sind noch nicht anhand von EMS gemessen.
Es gibt keinen Abfrage-/Datei-/Netzwerkzugriff und keinen Calc-Start.
Grundvertrag: [Microsoft Worksheet.QueryTables](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.querytables).

**Ab 0.1.12 Range.Select als Diagnosezustand.** Im tatsächlichen EMS-0.1.11-Lauf liefert
Application.Range mit Flags 3 und einem BSTR die Adresse A1 erfolgreich. Ein vorheriger Versuch
mit Flags 1 wird abgelehnt; EMS fällt anschließend erfolgreich auf Flags 3 zurück.
GetTypeInfo bleibt nicht implementiert, verhindert diesen beobachteten Fallback aber nicht.
Als Nächstes fehlt `select` auf dem Range-Objekt. Der neue Select-Member (DISPID 0xEB) akzeptiert
METHOD oder METHOD|PROPERTYGET ohne Argumente. Sein Diagnoseergebnis ist VT_EMPTY. Er merkt sich
eine schwache Range-Referenz als Auswahl und protokolliert COM.Range.Select mit Adresse/Worksheet.
Das Objekt muss noch zum aktiven Workbook gehören; sonst wird 0x800A03EC geliefert. Add setzt die
Auswahl zurück, Quit ebenfalls und sperrt weitere Range-Aufrufe. Andere Objekttypen bieten Select
nicht an. Der Diagnoseaufruf öffnet keine UI und ändert keinen Zellinhalt.
Grundvertrag: [Microsoft Range.Select](https://learn.microsoft.com/en-us/office/vba/api/excel.range.select).

**Ab 0.1.11 Application.Range als Diagnose.** Der EMS-Lauf um 17:42 Uhr bestätigt ProtectContents
mit S_OK; anschließend fehlt `range` auf Application. Range (DISPID 0xC5) unterstützt nun
PROPERTYGET/METHOD|PROPERTYGET mit obligatorischem Cell1 und optionalem Cell2. Positionsargumente
werden aus umgekehrter COM-Reihenfolge gebunden; benannte Parameter Cell1/Cell2 verwenden IDs 0/1.
Gemischte benannte/positionale Argumente werden eindeutig zugeordnet; doppelte oder unbekannte
benannte Parameter bleiben Fehler. Cell1 muss BSTR sein. Cell2 kann BSTR, VT_EMPTY oder Missing
(VT_ERROR/DISP_E_PARAMNOTFOUND) sein. Andere Typen liefern einen Typfehler samt COM-Argumentindex.

DiagnosticRangeAddress prüft ein begrenztes, rechteckiges A1-Format: einzelne Zellen, Zellrechtecke,
ganze Zeilen/Spalten, absolute Bezüge; maximal 1.048.576 Zeilen und 16.384 Spalten. Endpunkte werden
normalisiert, ohne Zellflächen zu allokieren. Formeln, Blattpräfixe, Namen, Vereinigungen, Schnittmengen
und Range-Objekte als Argumente werden noch nicht ausgewertet. Fehlerhafte Adressen liefern E_INVALIDARG.
Ohne aktives Workbook schlägt Range fehl. Das zurückgegebene Diagnoseobjekt hält sein Worksheet,
darüber Workbook und Application, am Leben. Application ist sein bislang einziger unterstützter Member.
Die Bindung bleibt bestehen, auch wenn ein späteres Add das aktive Workbook wechselt. Quit sperrt auch
Range. COM.Range erfasst Objekt-/Worksheet-Bezug und kanonische Adresse, keine Zellwerte.
Die aktive-Blatt-Erzeugung wird für Range und ActiveSheet gemeinsam verwendet.
Grundvertrag und weitergehende, noch nicht implementierte Formen:
[Microsoft Application.Range](https://learn.microsoft.com/en-us/office/vba/api/excel.application.range).

**Ab 0.1.10 Worksheet.ProtectContents.** Zwei EMS-Versuche im 0.1.9-Log erreichen ActiveSheet und
fragen danach `protectcontents` auf Worksheet ab. GetIDsOfNames löst den Namen nun nur auf Worksheet
auf (DISPID 0x124). PROPERTYGET oder METHOD|PROPERTYGET ohne Argumente liefern VT_BOOL/False für das
ungeschützte Diagnoseblatt. Schreibzugriffe, Methodenaufruf ohne Getter-Flag und Getter-Argumente
werden abgelehnt. Auf Application, Workbooks und Workbook wird der Member nicht angeboten.
Nach Quit liefert auch diese Eigenschaft CO_E_OBJNOTCONNECTED. Es gibt noch keine Protect-/Unprotect-
Methoden oder geschützte Importblätter. Der Rückgabetyp folgt
[Microsoft ProtectContents](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.protectcontents).

**Ab 0.1.9 Application.ActiveSheet als Diagnose.** Der EMS-Lauf um 17:15 Uhr bestätigt Add als
METHOD ohne Argumente, danach fehlt `activesheet` auf Application. Die Eigenschaft liefert jetzt
VT_DISPATCH auf ein eigenständiges Worksheet des zuletzt durch Add erzeugten Workbook-Modells.
Vor dem ersten Add liefert sie VT_DISPATCH/null. Wiederholte Zugriffe auf dasselbe aktive Workbook
liefern dieselbe COM-Identität; jedes neue Add wechselt auf ein eigenes Workbook/Worksheet.
Der Zugriff akzeptiert PROPERTYGET oder METHOD|PROPERTYGET ohne Argumente.
Worksheet unterstützt bisher ausschließlich den Application-Rückverweis. Workbooks-Member werden
auf Worksheet nicht angeboten. Eine lebende Worksheet-Referenz hält das Workbook, dessen Referenz
die Application hält. Die Modellcaches sind schwach; dadurch entsteht kein Referenzzyklus.
Quit sperrt auch Worksheet-Aufrufe. Es gibt keine Blattdaten und keinen Dateizugriff.
Grundvertrag: [Microsoft ActiveSheet](https://learn.microsoft.com/en-us/office/vba/api/excel.application.activesheet).

**Ab 0.1.8 Workbooks.Add als Diagnose.** Zwei EMS-Versuche um 17:05 Uhr bestätigen `add` auf
Workbooks. GetIDsOfNames löst Add (DISPID 0xB5) und optional Template (Parameter-ID 0) auf.
METHOD und METHOD|PROPERTYGET akzeptieren kein Argument oder einen optionalen Template-Wert:
VT_EMPTY, VT_ERROR/DISP_E_PARAMNOTFOUND, VT_BSTR sowie VT_I2/VT_I4 als Diagnosekonstanten.
Andere Typen, beliebige Fehlerwerte, zusätzliche Argumente und unbekannte benannte Parameter liefern
COM-Fehler. Numerische Template-Werte werden nur typisiert akzeptiert, noch nicht als Blattarten umgesetzt.
Eine Dateivorlage wird nicht gelesen. COM.Workbooks.Add protokolliert Typ und Objektbezug sowie
`diagnosticOnly=true`, `templateImported=false`; Argumentwerte bleiben weiterhin explizites Opt-in.

Jeder Add-Aufruf liefert ein eigenes Workbook-IDispatch mit Application-Rückverweis. Workbooks und
Workbook haben getrennte Memberlisten; Workbook unterstützt bislang ausschließlich Application.
Seine Referenzen halten die Application unabhängig vom Collection-Objekt am Leben. Quit sperrt auch
Workbook-Operationen. Es gibt noch keinen Blattinhalt, kein Öffnen/Importieren und keinen Calc-Start.
Grundvertrag: [Microsoft Workbooks.Add](https://learn.microsoft.com/office/vba/api/Excel.workbooks.add).

**Ab 0.1.7 Workbooks und Diagnose-Quit.** Der EMS-Lauf um 16:54 Uhr setzt Visible=False mit
VT_BOOL und DISPID_PROPERTYPUT erfolgreich. Danach fehlen die Namen `workbooks` und beim Aufräumen
`quit`. Die neue Workbooks-Eigenschaft liefert ein eigenes, pro Application zwischengespeichertes
IDispatch-Objekt. Seine Application-Eigenschaft liefert das Elternobjekt. Der Cache hält keine starke
Kindreferenz; ein lebendes Kind hält eine Referenz auf seine Application, die beim letzten Release
des Kindes freigegeben wird. Dadurch entsteht kein Referenzzyklus. Native Speicherfreigabe bleibt
am geordneten Host-Shutdown, damit COM-Pointer bis zur abschließenden Laufzeitbereinigung gültig bleiben.

Application und Workbooks haben getrennte Memberlisten. Fremde DISPIDs bleiben abgelehnt.
Quit akzeptiert METHOD beziehungsweise METHOD|PROPERTYGET ohne Argumente, protokolliert COM.Quit,
markiert ausschließlich die zugehörige Application als geschlossen und setzt Visible zurück.
Weitere Operationen auf ihr oder ihren Kindern liefern CO_E_OBJNOTCONNECTED; wiederholtes Quit
ist für die Diagnosebereinigung zulässig. Keine fremden Prozesse, Dateien oder Calc-Fenster werden geschlossen.
Der Host wartet weiterhin auf die Freigabe seiner Objekte und die Leerlaufzeit.
Workbooks-/Quit-Inhalte über das gemessene Diagnosegerüst hinaus sind nicht implementiert.
Referenzen: [Workbooks](https://learn.microsoft.com/en-us/office/vba/api/excel.application.workbooks),
[Quit](https://learn.microsoft.com/en-us/office/vba/api/excel.application.quit).

**Ab 0.1.6 zusätzlich Visible als Diagnosezustand.** Im tatsächlichen EMS-Lauf mit Testwert 16.0
wird nach Application/Version erneut Application und dann `visible` abgefragt. Das Fehlerbild nennt
`of_connecttoexcel`, Zeile 81. Ein Invoke auf Visible wurde wegen unbekanntem Namen noch nicht gesendet.
Der Server unterstützt nun PROPERTYGET sowie METHOD|PROPERTYGET ohne Argumente und PROPERTYPUT mit
einem benannten DISPID_PROPERTYPUT-Argument vom Typ VT_BOOL (0/-1). Der Zustand startet pro Objekt
mit false; falsche Argumentzahl, Typen und fehlender benannter Parameter liefern COM-Fehler.
PROPERTYPUTREF bleibt abgelehnt. `COM.Visible` protokolliert den angeforderten Zustand ohne allgemeine
Zellwertprotokollierung. Im Diagnoseserver öffnet dies kein Fenster und startet keinen Calc-Prozess.
Die Boolean-Signatur folgt [Microsofts Visible-Dokumentation](https://learn.microsoft.com/en-us/office/vba/api/excel.application.visible).

**Ab 0.1.4 zusätzlich Version.** Das echte EMS-Log von 15:30/15:31 Uhr bestätigt erfolgreiche
Application-Aufrufe und anschließend erfolglose Namensauflösung von `version` mit LCID 2048, 0 und 9.
Version wird jetzt als schreibgeschützter BSTR mit der tatsächlichen Wrapper-Produktversion geliefert;
kein installierter Excel-Server und keine Excel-16-Versionskompatibilität werden damit behauptet.
PROPERTYGET und METHOD|PROPERTYGET ohne Argumente werden unterstützt; VariantClear gibt den BSTR frei.
Eine EMS-Verzweigung anhand des Versionswerts ist noch nicht bekannt. Falls EMS den Wert numerisch
auswertet oder eine Mindestversion voraussetzt, muss diese Anforderung separat erfasst werden.
Siehe [Microsofts Rückgabetyp](https://learn.microsoft.com/en-us/office/vba/api/excel.application.version).

**Ab 0.1.3: Application-Eigenschaft implementiert.** EMS-Fehler 36 nennt den Zugriff auf `application`
in `n_cst_sendto.of_connecttoexcel`, Zeile 72. GetIDsOfNames löst den Namen ohne Beachtung der
Groß-/Kleinschreibung auf; PROPERTYGET (auch METHOD|PROPERTYGET) ohne Argumente liefert VT_DISPATCH
auf dasselbe Objekt mit AddRef. VariantClear gibt die Ergebnisreferenz frei. Schreibzugriffe und Argumente
werden abgelehnt. Die Prüfung umfasst echten x86-Prozessübergang und IUnknown-Identität.
Dies entspricht [Application.Application](https://learn.microsoft.com/en-us/office/vba/api/Excel.Application.Application).
Namen wie Workbooks/Open/Visible/Quit sind bisher nur Hypothesen aus der Todo.
Der Diagnosestub erfasst weitere Anforderungen,
keinen erfolgreichen vollständigen Export. Auch mit typisierten/benannten Invoke-Argumentlogs entstehen
keine automatisch passenden Rückgabeobjekte. SAFEARRAY, optionale Parameter und spezielle Excel-IIDs
müssen anhand der echten Aufrufe entworfen werden. Für andere Schnittstellen als IDispatch muss die
Marshaling-/VTable-Machbarkeit erneut bewertet werden.

Blocker: keine EMS.EXE, keine originale Exportmusterdatei und kein LibreOffice im Workspace/Testsystem.
Die synthetischen Testdateien bilden das beschriebene Format nach; sie ersetzen den Originalnachweis nicht.
