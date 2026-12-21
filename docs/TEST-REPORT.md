# Testbericht – Stand 21.12.2026

Aktueller Stand: **68 automatisierte Prüfungen sowie die lokale Originaldateiprüfung erfolgreich, 0 fehlgeschlagen**; zusätzlich erfolgreicher Test
des veröffentlichten Windows-x86-Programms einschließlich COM-Prozessübergang und geordnetem Shutdown.
Dies ist **keine Abnahme als EMS-Excel-Ersatz**.

## Fehlerbericht vom 21.12.2026: innere Anführungszeichen

Der Benutzertrace von Version 0.1.31 meldet zweimal denselben Refresh-Abbruch in Zeile 327:
„Zeichen nach schließendem Anführungszeichen.“ Die beiden gesicherten Eingabedateien sind
bytegleich. EMS hat innere Anführungszeichen in einem bereits umschlossenen Textfeld nicht
verdoppelt. COM-Aktivierung und Eingabepfadprüfung waren erfolgreich.

Der Konverter aktiviert nun die EMS-Kompatibilität des Parsers. Sobald ein nicht maskiertes
inneres Anführungszeichen erkannt wird, bleibt der innere Text dieses Feldes unverändert;
das äußere schließende Anführungszeichen vor Trennzeichen, Zeilenende oder Dateiende beendet
das Feld. Der Standardaufruf des Parsers bleibt streng. Bestehende RFC-Maskierung, eingebettete
Pipes, mehrzeilige Zellen sowie Zelllimits und Fehler für unvollständige Felder sind geprüft.

Die lokale Originaldateiprüfung lässt sich über `O365COMWRAPPER_TEST_EMS_REPORT` mit dem Pfad
einer der gesicherten HTML-Dateien zuschalten. Sie konvertiert 2.487 Zeilen mit 38 Nutzspalten,
vergleicht jeden Zelltext mit den umschlossenen Feldern der Originaldatei und validiert die XLSX
mit dem Open XML SDK. Die Eingabe und erzeugte Arbeitsmappen werden nicht versioniert.
Der erneute EMS-Lauf auf dem Terminalserver mit dieser Korrektur steht aus.

## Statusfenster und Fortschritt ab 0.1.31

Der Exporthost öffnet pro erfolgreicher Application-Aktivierung ein natives Statusfenster auf
einem eigenen STA-Thread. Die Oberfläche bleibt während synchroner COM-Verarbeitung bedienbar.
Der neue Oberflächentest prüft Vorbereitungstext, Fortschrittswechsel auf 65 Prozent, den
tatsächlichen Wert des Windows-Fortschrittsbalkens und die Fehlermeldung bis zum Schließen.
Der neue Konvertertest prüft begrenzte, monoton steigende Fortschrittsmeldungen sowie das
Ausbleiben von 100 Prozent bei einem ungültigen Import.

Der vorhandene native COM-Exporttest prüft zusätzlich, dass ein fehlgeschlagener zweiter Refresh
nach Quit und Objektfreigabe sichtbar bleibt. Erst nach dem Schließen des Fehlerfensters darf
der Host über seine Leerlauffrist enden. Der vollständige Testlauf ergibt 64/64 erfolgreiche
Prüfungen. Für das Self-contained-Paket prüft `scripts/Test-PublishedRefresh.ps1` denselben
Fehlerfenster-Lebenszyklus über den tatsächlichen veröffentlichten Apphost. Es werden nur
flüchtige eigene COM-Klassenfabriken verwendet, keine installierten Registrierungen verändert.

Der direkte EMS-Lauf mit sichtbarem Statusfenster auf dem Ziel-Terminalserver steht noch aus.

## Benutzer-/Sitzungs-TEMP und Eingabepfade ab 0.1.30

Das Log `20261216_45880_6c51a1103f53460db82b32469c24ffb5_0.jsonl` wurde gelesen. 0.1.28 wird
in Sitzung 111 im nicht erhöhten Benutzerkontext mit textRefreshEnabled=true aktiviert.
Die lokale TEXT-Verbindung nennt eine .html-Datei; Refresh(False) erreicht die Konvertierung,
scheitert aber um 08:59:25 an der AllowedInputDirectory-Prüfung. Das alte Log enthält keinen
vollständigen Quellpfad. Die genaue Abweichung ist daher noch zu bestätigen; sitzungsspezifisches
TEMP ist die Arbeitshypothese. Es liegt noch kein erfolgreicher Benutzerexport auf dem Zielserver vor.

0.1.30 erlaubt für die beiden Standardvorlagen den aufgelösten Sitzungspfad `%TEMP%\EMS` und
den bisherigen Profilpfad `%LOCALAPPDATA%\Temp\EMS`. Individuelle Roots bleiben exklusiv.
Drei neue Top-Level-Prüfungen konvertieren aus beiden Standardordnern einschließlich beibehaltener
alter Konfiguration, simulieren zwei Benutzer-/Sitzungskontexte mit demselben Settings-Objekt und
prüfen getrennte Root-/Ausgabepfade sowie Ablehnung des anderen Profils. Weiterhin werden individuelle
Roots, TEMP außerhalb der Freigabe, gleichnamige Nachbarordner, Traversal, falsche Endung und ADS geprüft.
Alle Testprofile liegen isoliert unter artifacts; die Umgebungsvariablen werden danach wiederhergestellt.
Status und Fehlermeldung enthalten die konkreten Roots; COM.Refresh.Input protokolliert zusätzlich TEMP.
Belege: `artifacts/test-0.1.30-results.txt`, `artifacts/self-contained-0.1.30-results.txt`,
`artifacts/self-contained-refresh-0.1.30-results.txt`. Ein echter Mehrbenutzer-Terminalserverlauf ist
dadurch nicht ersetzt.

## Automatische COM-Aktivierung ohne Konsole ab 0.1.29

Das Bildschirmfoto `Bildschirmfoto vom 2026-12-15 22-28-45.png` zeigt den funktionierenden
Calc-Export hinter einem sichtbaren, automatisch gestarteten COM-Serverfenster (30-Sekunden-Timeout).
0.1.29 verwendet einen WinExe-Apphost; automatische Embedding-Starts legen keine Konsole an.
Manuelle Befehle behalten Konsolenunterstützung einschließlich umgeleiteter Ein-/Ausgabe.
Die 59 Kernprüfungen bleiben erhalten. Die veröffentlichte CLI-Probe prüft weiterhin Ausgabe,
Exitcodes, Konvertierung, Diagnosehost und COM. Test-PublishedRefresh prüft zusätzlich den
PE-Subsystemwert 2 (Windows GUI) des tatsächlichen Self-contained-Apphosts und consoleAttached=false
im Aktivierungslog, danach den vollständigen COM-Export und Calc-Testpeer mit gleicher SID/Sitzung.
Belege: `artifacts/test-0.1.29-results.txt`, `artifacts/self-contained-0.1.29-results.txt`,
`artifacts/self-contained-refresh-0.1.29-results.txt`. Windows Terminal auf dem Zielserver muss
nach Aktualisierung der installierten EXE noch geprüft werden.

## Administrator-Export ab 0.1.28

Das Log `20261215_31168_eb8729f9f7674c1e811717736d03bcbd_0.jsonl` zeigt 0.1.27 im Modus
ElevatedDiagnostics mit textRefreshEnabled=false. EMS ruft Refresh(False) mit Flags 1 und 3 auf;
der Diagnosehost lehnt dies erwartungsgemäß mit E_NOTIMPL ab. Danach hat der Benutzer ausdrücklich
auch Export im Administratorkonto verlangt. 0.1.28 entfernt die Sperren für erhöhte Activation,
TextRefreshExporter und LibreOfficeLauncher. Diagnose bleibt ein separater Modus ohne Export.

Die Modusprüfung deckt normale und erhöhte Activation sowie den weiterhin notwendigen Opt-in
für erhöhte Diagnose ab. Der echte COM-Refresh-Test prüft zusätzlich, dass der Calc-Testpeer
denselben Erhöhungszustand wie der Aufrufer behält. Calc.Start wird auf SID, Sitzung und elevated
geprüft. Testanzahl weiterhin 59. Belege: `artifacts/test-0.1.28-results.txt`,
`artifacts/self-contained-0.1.28-results.txt`, `artifacts/self-contained-refresh-0.1.28-results.txt`.
Die hiesigen Prozesstests laufen mit dem vorhandenen gefilterten Token. Ein tatsächlicher Lauf
mit erhöhtem Token und echter Calc-Oberfläche muss auf dem Terminalserver geprüft werden.

## TEXT-Refresh und Benutzerkontext ab 0.1.27

Das Log `20261215_85644_5a57751f164842d49dc2afa69d6856d3_0.jsonl` wurde gelesen:
um 21:46:43 setzt EMS ParseType=1, OtherDelimiter="|" und die 39 Spaltentypen als SAFEARRAY(I4)
erfolgreich. Danach fehlt Refresh. Dessen tatsächliche Argumente sind im Zieltrace noch nicht belegt.
Der neue Binder akzeptiert METHOD 1/3 mit optionalem booleschem BackgroundQuery, EMPTY oder Missing,
einschließlich benanntem Parameter. Diagnosemodi antworten auf gültige Refresh-Aufrufe E_NOTIMPL.

Vier neue Top-Level-Fälle prüfen General/Text einschließlich Datum und Formelschutz ohne Änderung
der globalen Konfiguration/Quelle, Ablehnung nicht unterstützter Formate, Pfad-/BOM-Grenzen und einen
echten COM-Export mit 39 Spalten. Letzterer startet einen normalen eigenen COM-Testhost, erstellt
die QueryTable, überträgt das gemessene I4-Array und ruft Refresh mit BackgroundQuery=False auf.
Die fertige XLSX hat 2 Zeilen/39 Spalten und unveränderte Textkennungen; numerische Spalten sind
numerisch. Visible=False hält Calc zurück, späteres Visible=True startet den Testpeer genau einmal.
Der Test prüft SID und Session-ID des Peers, Importlog und Fehler bei erneutem Refresh mit einem
nicht unterstützten Format. Die bestehende native Diagnoseprobe prüft Methoden-/Typ-/Anzahlfehler
und dass Diagnose-Refresh keinen Import behauptet. Alle Optionen bleiben nach Quit gesperrt.
Belege: `artifacts/test-0.1.27-results.txt`, `artifacts/self-contained-0.1.27-results.txt`.
`scripts/Test-PublishedRefresh.ps1` prüft zusätzlich den veröffentlichten Self-contained-Host über
eine eigene flüchtige COM-Klassenfabrik mit dem nativen Testclient. Dabei werden 39 Spalten,
unveränderte Quelle, genau ein Calc-Testpeer mit gleicher SID/Sitzung und geordneter Shutdown geprüft.
Beleg: `artifacts/self-contained-refresh-0.1.27-results.txt`. Das Skript benötigt den gebauten
Testclient und läuft ausschließlich als Standardbenutzer; produktive Registrierung wird nicht geändert.
Kein echter EMS- oder LibreOffice-Anzeigetest; insbesondere mehrere Terminalserverbenutzer und
die Aktualisierung der globalen Installation sind weiterhin vor Ort zu prüfen.

## Gemeinsames Textimport-Diagnosepaket ab 0.1.26

Der Benutzer hat ausdrücklich zugestimmt, wahrscheinliche Folgeoptionen gemeinsam zu ergänzen.
Zusätzlich zu TextFileParseType sind deshalb 18 voraussichtliche Optionen implementiert
(vollständige Liste in README und `DiagnosticServer.TextImport.cs`). Sie sind bislang nicht im
EMS-Trace nachgewiesen. Die drei COM-Prozessproben prüfen alle Optionen über die Prozessgrenze:
Namensauflösung, Getter 2/3, Änderungen und Rücksetzen, boolesche/integer/BSTR-/SAFEARRAY-Werte,
Typ-/Bereichsfehler ohne Zustandsänderung, falsche Aufrufflags und fremde Objekte, Sperre nach Quit.
Bei Arrays werden VARIANT-, I2- und I4-Elemente sowie fehlerhafte/rangfalsche/leere Arrays geprüft.
OtherDelimiter nutzt wie Excel nur das erste Zeichen einer längeren Eingabe.
Die längere vollständige COM-Probe hat jetzt ein Clientzeitlimit von 90 statt 30 Sekunden.
Die Anzahl bleibt 55 Top-Level-Testfälle. Belege sind die nachfolgenden 0.1.26-Dateien.
Das Paket führt keinen Import und keinen Refresh aus; ein EMS-End-to-End-Erfolg ist nicht belegt.

## TextFileParseType-Diagnosezustand ab 0.1.26

Das Log `20261215_40544_1f48c126d0da44d081eacb404d710992_0.jsonl` wurde gelesen.
Host 0.1.25 mit Versionsvorgabe 16.0: um 21:32:10 setzt EMS RefreshPeriod=0 erfolgreich
mit Flags 4, VT_I4 und DISPID_PROPERTYPUT. Danach fehlt `textfileparsetype` bei LCID 2048/0/9.
Ein Invoke auf TextFileParseType und dessen tatsächlicher EMS-Wert sind noch nicht belegt.

0.1.26 ergänzt den unabhängigen Diagnose-Enum TextFileParseType mit Initialwert 1. Die drei
COM-Prozessproben prüfen Getter-Flags 2/3, VT_I2-/VT_I4-Setter für 1/2, VT_I4-Getter,
ungültige Enumwerte einschließlich 0, Typfehler mit Argumentindex und unveränderte Nachbaroptionen.
Ungültige Getter-Argumente, Methoden-/PUTREF-Zugriffe und Zugriffe auf fremden Objekten werden
abgelehnt; nach Quit ist die Eigenschaft gesperrt. Die Anzahl bleibt 55 Testfälle.
Belege: `artifacts/test-0.1.26-results.txt` und `artifacts/self-contained-0.1.26-results.txt`.
Es wird keine Textdatei eingelesen; Import, Refresh, Arbeitsmappenspeicherung und Calc-Start bleiben offen.

## RefreshPeriod-Diagnosezustand ab 0.1.25

Das Log `20261215_2848_28fe92fcafd3425887db995b14e3d9d1_0.jsonl` wurde gelesen.
Host 0.1.24 mit Versionsvorgabe 16.0: um 21:11:07 setzt EMS AdjustColumnWidth=True erfolgreich
mit Flags 4, VT_BOOL und DISPID_PROPERTYPUT. Danach fehlt `refreshperiod` bei LCID 2048/0/9.
Ein Invoke auf RefreshPeriod und dessen tatsächlicher EMS-Wert sind noch nicht belegt.

0.1.25 ergänzt einen unabhängigen Minutenwert RefreshPeriod, diagnostisch initial 0. Die drei
COM-Prozessproben prüfen Getter-Flags 2/3, VT_I2-/VT_I4-Setter für 0/1/32767, VT_I4-Getter,
negative und zu große Werte, Typfehler mit Argumentindex und unveränderte Nachbaroptionen.
Ungültige Getter-Argumente, Methoden-/PUTREF-Zugriffe und Zugriffe auf fremden Objekten werden
abgelehnt; nach Quit ist die Eigenschaft gesperrt. Die Anzahl bleibt 55 Testfälle.
Belege: `artifacts/test-0.1.25-results.txt` und `artifacts/self-contained-0.1.25-results.txt`.
Es wird kein Timer gestartet; Import, Refresh, Arbeitsmappenspeicherung und Calc-Start bleiben offen.

## AdjustColumnWidth-Diagnosezustand ab 0.1.24

Das Log `20261215_3480_113cdbab1a6a40ccb1e4747611397a32_0.jsonl` wurde gelesen.
Host 0.1.23 mit Versionsvorgabe 16.0: um 20:57:05 setzt EMS SaveData=True erfolgreich
mit Flags 4, VT_BOOL und DISPID_PROPERTYPUT. Danach fehlt `adjustcolumnwidth` bei LCID 2048/0/9.
Ein Invoke auf AdjustColumnWidth und dessen tatsächlicher EMS-Wert sind noch nicht belegt.

0.1.24 ergänzt einen unabhängigen Boolean AdjustColumnWidth mit Initialwert True. Die drei
COM-Prozessproben prüfen Getter-Flags 2/3, True/False-Wechsel, unveränderte SaveData-/SavePassword-/
RefreshStyle-/weitere Optionszustände sowie Typfehler mit Argumentindex und unveränderten Zustand
nach Fehler. Ungültige Getter-Argumente, Methoden-/PUTREF-Zugriffe und Zugriffe auf fremden Objekten
werden abgelehnt; nach Quit ist die Eigenschaft gesperrt. Die Anzahl bleibt 55 Testfälle.
Belege: `artifacts/test-0.1.24-results.txt` und `artifacts/self-contained-0.1.24-results.txt`.
Die Option verändert keine Spaltenbreiten; Import, Refresh, Arbeitsmappenspeicherung und Calc-Start bleiben offen.

## SaveData-Diagnosezustand ab 0.1.23

Das Log `20261215_35184_dda719a4c18d4c20ba2e19af17cdf49d_0.jsonl` wurde gelesen.
Host 0.1.22 mit Versionsvorgabe 16.0: um 20:28:23 setzt EMS SavePassword=False erfolgreich
mit Flags 4, VT_BOOL und DISPID_PROPERTYPUT. Danach fehlt `savedata` bei LCID 2048/0/9.
Ein Invoke auf SaveData und dessen tatsächlicher EMS-Wert sind noch nicht belegt.

0.1.23 ergänzt einen unabhängigen Diagnose-Boolean SaveData, initial False. Die COM-Prozessproben
prüfen Getter-Flags 2/3, True/False-Wechsel, unveränderte SavePassword-/RefreshStyle-/weitere
Optionszustände, Typfehler mit Argumentindex und unveränderten Zustand nach Fehler. Ungültige
Getter-Argumente, Methoden-/PUTREF-Zugriffe und Zugriffe auf fremden Objekten werden abgelehnt;
nach Quit ist die Eigenschaft gesperrt. Die Anzahl bleibt 55 Testfälle. Belege:
`artifacts/test-0.1.23-results.txt` und `artifacts/self-contained-0.1.23-results.txt`.
Die Option speichert noch keine Daten; Import, Refresh, Arbeitsmappenspeicherung und Calc-Start bleiben offen.

## SavePassword-Diagnosezustand ab 0.1.22

Das Log `20261215_71988_8ccebd1ab64c478a90af5ec4aaadf614_0.jsonl` wurde gelesen.
Host 0.1.21 mit Versionsvorgabe 16.0: um 20:04:55 setzt EMS RefreshStyle=0 mit Flags 4,
VT_I4 und benanntem DISPID_PROPERTYPUT erfolgreich. Danach fehlt `savepassword` bei LCID 2048/0/9.
Ein Invoke auf die neue Boolean-Einstellung ist vom Ziel noch nicht belegt.

0.1.22 ergänzt SavePassword als gespeicherten Diagnose-Boolean, initial False. Die erweiterten
drei COM-Prozessproben prüfen Getter-Flags 2/3, True/False-Wechsel über PROPERTYPUT, unveränderte
RefreshStyle-/RefreshOnFileOpen-/PreserveFormatting-Zustände während der Wechsel, Typfehler samt
COM-Argumentindex und unveränderten Zustand nach Fehler. Falsche Getter-Argumente, Methoden-/PUTREF-
Zugriffe und Member auf fremden Objekten bleiben abgelehnt. Nach Quit ist die Eigenschaft gesperrt.
Die Anzahl bleibt 55 Testfälle. Belege: `artifacts/test-0.1.22-results.txt` und
`artifacts/self-contained-0.1.22-results.txt`. Es wird ausschließlich die Option im Diagnosemodell
gespeichert; Dateiimport, Refresh, Dokumentenspeicherung und Calc-Start bleiben offen.

## RefreshStyle-Diagnosezustand ab 0.1.21

Das Log `20261215_93284_b7e8dca09f514f009f372d10515c1bad_0.jsonl` wurde gelesen.
Host 0.1.20 mit Versionsvorgabe 16.0: um 19:40:50 setzt EMS RefreshOnFileOpen=False mit
Flags 4, VT_BOOL und benanntem DISPID_PROPERTYPUT erfolgreich. Danach fehlt `refreshstyle`
bei LCID 2048/0/9. Ein Invoke auf die numerische Einstellung ist vom Ziel noch nicht belegt.

0.1.21 ergänzt RefreshStyle als gespeicherten Diagnose-Enum mit Initialwert 1. Die erweiterten
drei COM-Prozessproben prüfen Getter-Flags 2/3 und VT_I4, alle Werte 0/1/2 jeweils mit VT_I2 und
VT_I4, negative/zu große Werte einschließlich Int32-Grenzen, unveränderten Zustand nach Fehler,
Boolean-Typfehler samt Argumentindex sowie unabhängige RefreshOnFileOpen-/PreserveFormatting-Zustände.
Falsche Getter-Argumente, Methoden-/PUTREF-Zugriffe und Member auf fremden Objekten bleiben abgelehnt.
Nach Quit ist die Eigenschaft gesperrt. Die Anzahl bleibt 55 Testfälle.
Belege: `artifacts/test-0.1.21-results.txt`, `artifacts/self-contained-0.1.21-results.txt`.
Es werden keine Zeilen/Zellen geändert. Import/Refresh und Calc-Start bleiben offen.

## RefreshOnFileOpen-Diagnosezustand ab 0.1.20

Das Log `20261215_37156_8387d2f5366a4766a07ba7330ade0e2c_0.jsonl` wurde gelesen.
Host 0.1.19 mit Versionsvorgabe 16.0: um 19:30:51 setzt EMS PreserveFormatting=True mit
Flags 4, VT_BOOL und benanntem DISPID_PROPERTYPUT erfolgreich. Danach fehlt `refreshonfileopen`
bei LCID 2048/0/9. Ein Invoke auf die Eigenschaft ist vom Ziel noch nicht belegt.

0.1.20 ergänzt RefreshOnFileOpen als gespeicherten Diagnose-Boolean, initial False.
Die erweiterten drei COM-Prozessproben prüfen Getter-Flags 2/3, True/False-Wechsel über PROPERTYPUT,
unveränderte FieldNames-/RowNumbers-/FillAdjacentFormulas-/PreserveFormatting-Zustände während der
Wechsel, Typfehler samt COM-Argumentindex und unveränderten Zustand nach Fehler. Falsche Getter-
Argumente, Methoden-/PUTREF-Zugriffe und Member auf fremden Objekten bleiben abgelehnt. Nach Quit
ist die Eigenschaft gesperrt. Die Anzahl bleibt 55 Testfälle. Belege: `artifacts/test-0.1.20-results.txt`
und `artifacts/self-contained-0.1.20-results.txt`. Es wird kein Refresh gestartet;
Dateiimport und Calc-Start bleiben offen.

## PreserveFormatting-Diagnosezustand ab 0.1.19

Das Log `20261215_67092_859ad2409c1d4413802aaa70e958ad91_0.jsonl` wurde gelesen.
Host 0.1.18 mit Versionsvorgabe 16.0: um 19:22:25 setzt EMS FillAdjacentFormulas=False mit
Flags 4, VT_BOOL und benanntem DISPID_PROPERTYPUT erfolgreich. Danach fehlt `preserveformatting`
bei LCID 2048/0/9. Ein Invoke auf die Eigenschaft ist vom Ziel noch nicht belegt.

0.1.19 ergänzt PreserveFormatting als gespeicherten Diagnose-Boolean, initial True.
Die erweiterten drei COM-Prozessproben prüfen Getter-Flags 2/3, False/True/False-Wechsel über
PROPERTYPUT, unveränderte FieldNames-/RowNumbers-/FillAdjacentFormulas-Zustände während der Wechsel,
Typfehler samt COM-Argumentindex und unveränderten Zustand nach Fehler. Falsche Getter-Argumente,
Methoden-/PUTREF-Zugriffe und Member auf fremden Objekten bleiben abgelehnt. Nach Quit ist die
Eigenschaft gesperrt. Die Anzahl bleibt 55 Testfälle. Belege: `artifacts/test-0.1.19-results.txt` und
`artifacts/self-contained-0.1.19-results.txt`. Es werden keine Formatierungen angewendet;
Import/Refresh und Calc-Start bleiben offen.

## FillAdjacentFormulas-Diagnosezustand ab 0.1.18

Das Log `20261215_81768_54045b0e0cf0441781565fbbd3b5abd3_0.jsonl` wurde gelesen.
Host 0.1.17 mit Versionsvorgabe 16.0: um 19:08:20 setzt EMS RowNumbers=False mit Flags 4,
VT_BOOL und benanntem DISPID_PROPERTYPUT erfolgreich. Danach fehlt `filladjacentformulas` bei
LCID 2048/0/9. Ein Invoke auf die Eigenschaft ist vom Ziel noch nicht belegt.

0.1.18 ergänzt FillAdjacentFormulas als gespeicherten Diagnose-Boolean, initial False.
Die erweiterten drei COM-Prozessproben prüfen Getter-Flags 2/3, True/False-Wechsel über PROPERTYPUT,
unveränderte FieldNames-/RowNumbers-Zustände während der Wechsel, Typfehler samt COM-Argumentindex
und unveränderten Zustand nach Fehler. Falsche Getter-Argumente, Methoden-/PUTREF-Zugriffe und Member
auf fremden Objekten bleiben abgelehnt. Nach Quit ist die Eigenschaft gesperrt.
Die Anzahl bleibt 55 Testfälle. Belege: `artifacts/test-0.1.18-results.txt` und
`artifacts/self-contained-0.1.18-results.txt`. Es werden keine Formeln oder Zellen verändert;
Import/Refresh und Calc-Start bleiben offen.

## RowNumbers-Diagnosezustand ab 0.1.17

Das Log `20261215_82664_d56ab500100f42d9b085626709d9ddd0_0.jsonl` wurde gelesen.
Host 0.1.16 mit Versionsvorgabe 16.0: um 18:56:52 setzt EMS FieldNames=True mit Flags 4,
VT_BOOL und benanntem DISPID_PROPERTYPUT erfolgreich. Danach fehlt `rownumbers` bei LCID 2048/0/9.
Ein RowNumbers-Invoke und dessen tatsächlicher Wert sind vom Ziel noch nicht belegt.

0.1.17 ergänzt RowNumbers als pro QueryTable gespeicherten Diagnose-Boolean, initial False.
Die erweiterten drei COM-Prozessproben prüfen Getter-Flags 2/3, True/False-Wechsel über PROPERTYPUT,
unverändertes FieldNames=False während der Wechsel, Typfehler samt COM-Argumentindex und unveränderten
RowNumbers-Zustand nach Fehler. Falsche Getter-Argumente, Methoden-/PUTREF-Zugriffe und Member auf
fremden Objekten bleiben abgelehnt. Nach Quit ist die Eigenschaft gesperrt. Die bestehenden Visible-,
FieldNames- und Name-Proben prüfen weiterhin die Unabhängigkeit der gemeinsam dispatchten Zustände.
Die Anzahl bleibt 55 Testfälle. Belege: `artifacts/test-0.1.17-results.txt` und
`artifacts/self-contained-0.1.17-results.txt`. Anwendung beim Import und Calc-Start bleiben offen.

## FieldNames-Diagnosezustand ab 0.1.16

Das Log `20261215_35072_885f9a9371604e698759a6e01e7d4d70_0.jsonl` wurde gelesen.
Host 0.1.15 mit Versionsvorgabe 16.0: um 18:49:20 setzt EMS QueryTable.Name mit Flags 4,
VT_BSTR und benanntem DISPID_PROPERTYPUT erfolgreich. Der gespeicherte Name ist neun Zeichen lang;
der Inhalt bleibt bei ausgeschaltetem Werte-Logging verborgen. Danach fehlt `fieldnames` bei LCID
2048/0/9. Ein FieldNames-Invoke ist bislang vom Ziel noch nicht belegt.

0.1.16 ergänzt FieldNames als pro QueryTable gespeicherten Boolean mit Standardwert True.
Die erweiterten drei COM-Prozessproben prüfen Standardwert und Getter-Flags 2/3, False/True/False-
Wechsel über PROPERTYPUT, Fehler für Nicht-Boolean samt COM-Argumentindex, unveränderten Zustand
nach Typfehler und Unabhängigkeit von QueryTable.Name. Falsche Getter-Argumente, Methoden-/PUTREF-
Zugriffe und Member auf fremden Objekten bleiben abgelehnt. Nach Quit ist die Eigenschaft gesperrt.
Die Visible-Probe bleibt bestehen und prüft gleichzeitig den gemeinsam verwendeten Boolean-Dispatcher.
Die Anzahl bleibt 55 Testfälle. Belege: `artifacts/test-0.1.16-results.txt` und
`artifacts/self-contained-0.1.16-results.txt`. Importverhalten und Calc-Start bleiben offen.

## QueryTable.Name ab 0.1.15

Das Log `20261215_69096_5ad095998b8f49f48959e8e73d1faa50_0.jsonl` wurde gelesen.
Host 0.1.14 mit Versionsvorgabe 16.0: um 18:41:01 liefert QueryTables.Add mit Flags 1,
zwei Positionsargumenten [VT_DISPATCH, VT_BSTR] und ohne SQL S_OK. Verbindungsart TEXT, Quelle
`Suchliste Arbeitsaufträge_15.12.2026_Administrator.html`, Destination A1. Es wird ein eigenes
QueryTable-Objekt zurückgegeben; imported=false dokumentiert ausdrücklich den fehlenden Import.
Darauf fehlt `name` bei LCID 2048/0/9. Ob EMS liest oder schreibt, wird erst nach Auflösung sichtbar.

0.1.15 ergänzt Name mit BSTR-Getter und -Setter. Die erweiterten drei Prozessproben prüfen einen
Standardnamen, Unicode-Roundtrip, die Diagnose-Längengrenze 255, abgelehnte leere/Leerraum-/NUL-/
256-Zeichen-Namen mit unverändertem Zustand, Typfehler mit COM-Argumentindex, falsche Getter-
Argumente/Methoden-/PROPERTYPUTREF-Zugriffe, Objektabgrenzung und Sperre nach Quit.
COM.QueryTable.Name muss im Log stehen; der Rohname darf ohne Werte-Opt-in nicht darin erscheinen.
Die Anzahl bleibt 55 Testfälle. Belege: `artifacts/test-0.1.15-results.txt` und
`artifacts/self-contained-0.1.15-results.txt`. Dateiimport und Calc-Start bleiben offen.

## QueryTable-Diagnose durch Add ab 0.1.14

Das Log `20261215_34060_42b5914c8e7a41f696ead97bebdae1c6_0.jsonl` wurde gelesen.
Host 0.1.13 mit Versionsvorgabe 16.0: um 18:25:21 liefert Worksheet.QueryTables S_OK und eine
eigene Collection. Danach wird erneut Range(A1) erfolgreich angefordert; auf QueryTables fehlt
anschließend `add` bei LCID 2048/0/9. Seine tatsächliche EMS-Argumentliste ist noch unbekannt.

0.1.14 ergänzt QueryTables.Add mit Connection/Destination/Sql und einem eigenen QueryTable-Objekt.
Die erweiterten drei COM-Prozessproben prüfen zwei/drei Argumente in umgekehrter COM-Reihenfolge,
benannte und gemischte Argumente, optionale Missing-/Empty-/BSTR-SQL-Werte, die Namensauflösung
aller Parameter, tatsächliches VT_DISPATCH-Marshalling des nativen Range-Ziels und eigene Identität.
Typfehler samt COM-Argumentindex, Nicht-Range-Ziele, doppelte Parameter, fehlende Pflichtargumente
und PROPERTYGET bleiben Fehler. Eine alleinige QueryTable-Referenz hält sowohl Sammlung/Eltern als
auch Zielbereich am Leben; Application kann darüber wieder angefordert werden. Quit sperrt QueryTable;
der anschließende Shutdown bestätigt die Freigabe beider Abhängigkeitsketten. Die Anzahl bleibt 55.

Belege: `artifacts/test-0.1.14-results.txt`, `artifacts/self-contained-0.1.14-results.txt`.
Die veröffentlichte Probe prüft zusätzlich einen Zielbereich auf anderem Worksheet (0x800A03EC).
Die TEXT-Testquelle existiert nicht und wird nicht geöffnet. SQL-Testwerte werden nie ausgeführt.
COM.QueryTables.Add kennzeichnet den Vorgang ausdrücklich mit imported=false.
Der nächste Zieltest muss die EMS-Verbindung, Destination und weiteren QueryTable-Member erfassen.
Es gibt weiterhin keinen tatsächlichen Import oder Calc-Start.

## QueryTables-Collection ab 0.1.13

Das Log `20261215_83600_e7f20728d7b54f13b4e45a49ea3efd66_0.jsonl` wurde gelesen.
Host 0.1.12 mit Versionsvorgabe 16.0: um 18:17:12 liefert Range.Select auf A1 mit Flags 1 und
ohne Argumente S_OK. Anschließend wird ActiveSheet erneut erfolgreich abgefragt und darauf fehlt
`querytables` bei LCID 2048/0/9. Aufrufe auf dieser Sammlung sind mangels bisheriger Namensauflösung
noch unbekannt; ein Import ist nicht nachgewiesen.

0.1.13 ergänzt Worksheet.QueryTables als eigene, schreibgeschützte Diagnose-Collection.
Die erweiterten drei COM-Prozessproben prüfen Getter-Flags 2/3, gemischte Namensschreibweise,
stabile Collection-Identität, abgelehnte Argumente/Setter/Methodenaufrufe und Objektabgrenzung.
QueryTables darf weder den Namen Add noch Workbooks.Add-DISPID als bereits unterstützte Importmethode
anbieten. Eine alleinige QueryTables-Referenz hält die Elternkette am Leben; Application und Blatt
können darüber wieder angefordert werden. Quit sperrt QueryTables; Host-Shutdown bestätigt Freigabe.
COM.QueryTables muss im Log erscheinen. Die Anzahl bleibt 55 Testfälle.
Belege: `artifacts/test-0.1.13-results.txt`, `artifacts/self-contained-0.1.13-results.txt`.
Der nächste Zieltest erfasst die tatsächlich auf QueryTables benötigte Methode und ihre Signatur.
Zellinhalt, Dateiimport und Calc-Start bleiben offen.

## Range.Select ab 0.1.12

Das Log `20261215_57984_6cb4dbefb7e240af9b2b4365b4708be0_0.jsonl` wurde gelesen.
Host 0.1.11 mit Versionsvorgabe 16.0: um 18:06:55 wird Range zuerst mit Flags 1, dann nach
abgelehnter Typinformation mit Flags 3 und einem BSTR angefragt. Der zweite Zugriff liefert S_OK
und COM.Range dokumentiert A1. Danach fehlt `select` auf Range bei LCID 2048/0/9.

0.1.12 ergänzt Select als Diagnoseauswahl ohne UI oder Zelländerung. Die erweiterten drei COM-
Prozessproben prüfen gemischte Namensschreibweise, Flags 1/3, leeres Ergebnis, abgelehnte Getter-
Flags und Argumente, Objektabgrenzung, Ablehnung nach Wechsel des aktiven Workbook durch Add und
CO_E_OBJNOTCONNECTED nach Quit. COM.Range.Select muss im Log erscheinen. Der bestehende Range-
Lebensdauertest bleibt bestehen; Auswahlreferenzen dürfen den Shutdown nicht festhalten.
Die Anzahl bleibt 55 Testfälle. Belege: `artifacts/test-0.1.12-results.txt` und
`artifacts/self-contained-0.1.12-results.txt`. Zellinhalt, Dateiimport und Calc-Start bleiben offen.
Der nächste Zieltest erfasst die tatsächliche EMS-Select-Signatur und weitere Member.

## Range-Diagnose ab 0.1.11

Das Log `20261215_75644_e21d2831d1394bf48db37411acfc23ff_0.jsonl` wurde gelesen.
Host 0.1.10 mit Versionsvorgabe 16.0: um 17:42:40 liefert Worksheet.ProtectContents mit Flags 3
und ohne Argumente S_OK. Anschließend fehlt `range` auf Application bei LCID 2048/0/9.
Die tatsächlichen Range-Argumente sind mangels bisheriger Namensauflösung noch unbekannt.

0.1.11 ergänzt einen begrenzten A1-Parser und ein eigenes Range-Diagnoseobjekt. Drei neue Testfälle
prüfen einzelne/absolute Zellen, Rechtecke, zwei Endpunkte, ganze Zeilen/Spalten, Grenzwerte und
abgelehnte Formeln, Namen, Operatoren und unzulässige Adressen. Die erweiterten drei COM-Prozessproben
prüfen fehlendes aktives Blatt, einen/zwei BSTR-Parameter in umgekehrter COM-Reihenfolge, benannte und
gemischte Argumente, optionales Missing, fehlendes Cell1, Typfehler samt Index, ungültige Adressen und
abgelehnte Methoden-/Worksheet.Range-/Fremdobjektaufrufe. Das kanonische B2:D4 erscheint im Log.
Eine alleinige Range-Referenz hält Worksheet/Workbook/Application am Leben; Application kann über Range
erneut angefordert werden. Quit sperrt auch Range. Die Test-Clientgrenze beträgt wegen der gewachsenen
Objekt-/Argumentprobe nun 30 statt 10 Sekunden; Shutdown und alle Fehlerprüfungen bleiben verpflichtend.

Belege: `artifacts/test-0.1.11-results.txt`, `artifacts/self-contained-0.1.11-results.txt`.
55 Testfälle. Keine Zellinhalte, kein Import, kein Calc-Start. Auf dem Ziel müssen nun die tatsächliche
Adresse und die als Nächstes auf Range benötigten Member erfasst werden.

## ProtectContents ab 0.1.10

Das Log `20261215_48816_bfc421411e9a40a59abfe73f788a6a79_0.jsonl` wurde gelesen.
Host 0.1.9 mit Versionsvorgabe 16.0: zwei Versuche um 17:35:16/17:35:25 erreichen ActiveSheet
mit S_OK und erhalten ein Worksheet. Darauf fehlt jeweils `protectcontents` bei LCID 2048/0/9;
der anschließende Cleanup über Quit funktioniert. Kein ProtectContents-Invoke ist bislang vom Ziel belegt.

0.1.10 ergänzt den schreibgeschützten Getter für das ungeschützte Diagnoseblatt mit VT_BOOL/False.
Die erweiterten drei COM-Prozessproben prüfen gemischte Schreibweise, Getter-Flags 2/3, exakten Typ
und Wert, abgelehnte Setter-Flags 4/8, falsche Getter-Argumente und Methodenaufrufe, Abgrenzung von
Application/Workbooks/Workbook sowie CO_E_OBJNOTCONNECTED nach Quit. Die Anzahl bleibt 52 Testfälle.
Belege: `artifacts/test-0.1.10-results.txt`, `artifacts/self-contained-0.1.10-results.txt`.
Der nächste Zieltest muss den tatsächlichen Getter und den folgenden Worksheet-Aufruf erfassen.
Tabellenimport, Zell-/Blattdaten und Calc-Start sind weiterhin nicht abgenommen.

## ActiveSheet-Diagnose ab 0.1.9

Das Log `20261215_45256_31aeae5537f04dc7adfcfffcc825f500_0.jsonl` wurde gelesen.
Host 0.1.8 mit Versionsvorgabe 16.0: um 17:15:09 erfolgt Workbooks.Add mit Flags 1, ohne Argumente
oder Template. Ein eigenes Workbook wird erfolgreich zurückgegeben. Danach fehlt `activesheet`
auf Application bei LCID 2048/0/9. Worksheet-Member sind noch nicht sichtbar.

0.1.9 ergänzt ActiveSheet mit einem eigenen Worksheet-Diagnoseobjekt und der Zuordnung zur zuletzt
angelegten Arbeitsmappe. Die erweiterten drei Prozessproben prüfen Nothing vor Add, ein anderes
Worksheet nach jedem Add, stabile Identität bei wiederholtem Zugriff, falsche Getter-Argumente/-Flags,
Abgrenzung von Workbooks.Add auf Worksheet und die Lebensdauer bei ausschließlich gehaltener
Worksheet-Referenz. Nach Freigabe aller direkten Workbook-/Collection-/Application-Referenzen kann
Application über Worksheet erneut angefordert werden. Quit sperrt auch das Worksheet; anschließender
Host-Shutdown prüft die Freigabe der gesamten Referenzkette. Die Anzahl bleibt 52 Testfälle.
Belege: `artifacts/test-0.1.9-results.txt`, `artifacts/self-contained-0.1.9-results.txt`.
Tabellenimport, Zell-/Blattdaten und Calc-Start bleiben offen. Der nächste EMS-Test erfasst die
tatsächlich auf dem Worksheet benötigte Schnittstelle und deren Argumente.

## Workbook-Diagnose durch Add ab 0.1.8

Das Log `20261215_63600_086ea51918a94fd8be69f7105ea606e9_0.jsonl` wurde gelesen.
Host 0.1.7 mit Versionsvorgabe 16.0: zwei Versuche um 17:05:18/17:05:29 erreichen ein korrekt
zurückgegebenes Workbooks-Objekt. Darauf fehlt jeweils `add` bei LCID 2048/0/9.
Der jeweilige Cleanup über Application.Quit (Flags 1, keine Argumente) liefert anschließend S_OK.
Die EMS-Add-Argumente sind mangels bisheriger Namensauflösung weiterhin unbekannt.

0.1.8 erweitert die Prozessproben um Workbooks.Add: jeweils eigene Workbook-Identität, optionale
VT_EMPTY-/Missing-/BSTR-/I2-/I4-Templates, benannter Template-Parameter und Groß-/Kleinschreibung,
abgelehnte Bool-/Fehlerwerte, zusätzliche Argumente, unbekannte benannte Parameter und PROPERTYGET.
Die letzte Workbook-Referenz hält die Application nach Freigabe direkter Eltern-/Collection-Referenzen
am Leben. Application kann über das Workbook erneut angefordert werden; Quit sperrt alle Kinder.
Eine Unicode-Dateivorlage auf einem nicht vorhandenen Pfad wird ausschließlich diagnostisch erfasst,
ohne Zugriff oder Import. Die Probe kennzeichnet diesen begrenzten Vertrag ausdrücklich.
Die weiterhin 52 Testfälle sind erfolgreich. Belege: `artifacts/test-0.1.8-results.txt` und
`artifacts/self-contained-0.1.8-results.txt`. Letztere prüft zusätzlich die gemeinsame Add/Template-
Namensauflösung. Auf dem Ziel müssen nun die tatsächliche Add-Signatur und weitere Workbook-Member
erfasst werden. Kein EMS-Tabellenexport ist abgenommen.

## Workbooks-Objekt und Diagnose-Quit ab 0.1.7

Das Log `20261215_56512_3cdfce707489439cb1aea31165e8e432_0.jsonl` wurde gelesen.
Host 0.1.6 mit Versionsvorgabe 16.0: Visible wird um 16:54:19 mit Flags 4, VT_BOOL und benanntem
DISPID_PROPERTYPUT erfolgreich auf false gesetzt. Danach schlägt `workbooks` fehl; um 16:54:22
folgt der ebenfalls unbekannte Name `quit`. Für beide fehlen wegen abgelehnter Namensauflösung
noch tatsächliche EMS-Invoke-Signaturen. Kein Export wird als erfolgreich gewertet.

0.1.7 liefert für Workbooks ein eigenständiges Diagnoseobjekt und unterstützt Diagnose-Quit.
Die erweiterten drei COM-Prozessproben prüfen getrennte Objektidentität, stabile IUnknown-Identität
bei wiederholtem Workbooks-Zugriff, Application-Zugriff nach Freigabe der direkten Elternreferenz,
Abgrenzung von Application-/Workbooks-DISPIDs, ungültige Quit-Argumente/-Flags, wiederholtes Quit
und beendete Eltern-/Kindobjekte. Eine zweite, nicht beendete Application wird anschließend weiterhin
erfolgreich geprüft. Vollständiger Shutdown prüft zugleich, dass keine Kindreferenz den Host festhält.
Die Anzahl der Testfälle bleibt 52. Belege: `artifacts/test-0.1.7-results.txt` und
`artifacts/self-contained-0.1.7-results.txt`. Workbooks-Dateimethoden werden erst anhand weiterer
EMS-Aufrufe entworfen; diese Änderung öffnet keine Datei und startet Calc nicht.

## Visible-Diagnosezustand ab 0.1.6

Das Log `20261215_62704_3a9b918f3f59409390010a8e5f501995_0.jsonl` und
`Bildschirmfoto vom 2026-12-15 16-46-54.png` wurden gelesen. Host 0.1.5 protokolliert
`reportedVersion=16.0`, `versionOverride=true`. Am 15.12.2026 um 16:41:08 folgt auf erfolgreiche
Application-/Version-Aufrufe erneut Application, danach `visible` mit UNKNOWNNAME bei LCID 2048/0/9.
Das Bild bestätigt Fehler 36 beim Zugriff auf Visible in `of_connecttoexcel`, Zeile 81.
Damit geht der beobachtete Testlauf mit 16.0 über die bisher letzte Version-Abfrage hinaus.
Noch kein Invoke auf Visible und kein Tabellenexport sind in diesem Zieltest belegt.

0.1.6 implementiert Visible als pro Objekt gespeicherten Diagnose-Boolean, ohne UI-/Calc-Start.
Die erweiterten drei COM-Prozessproben prüfen VT_BOOL-Getter (Flags 2/3), PROPERTYPUT mit benanntem
Argument, true/false/true/false-Zustandswechsel, Typfehler samt Argumentindex, falsche Argumentzahl,
fehlendes DISPID_PROPERTYPUT und abgelehntes PROPERTYPUTREF. Getter nach Typfehler bleibt unverändert.
Die Anzahl der Testfälle bleibt 52. Belege: `artifacts/test-0.1.6-results.txt` und
`artifacts/self-contained-0.1.6-results.txt`. Der nächste EMS-Test mit Versionsvorgabe 16.0 muss
den tatsächlichen Visible-Zugriff und danach benötigte Member erfassen.

## Kontrollierter Versionsvergleich ab 0.1.5

Das zum Procmon-Wrapper-Versuch passende Log mit PID 74020 wurde nachgereicht und gelesen:
Application und Version liefern um 16:16:23 S_OK; bis ConsoleCancel um 16:19:36 kommen keine
weiteren Member hinzu. Die bereits um 16:16:22 fertig geschriebene 2.116-Byte-Exportdatei wird nicht
eingelesen. Eine Versionsverzweigung ist möglich, aber ohne kontrollierten Vergleich nicht bewiesen.

0.1.5 ergänzt daher `--diagnostic-excel-version 16.0`, ausschließlich bei `--diagnose --excel`.
Der Host gibt den vorgegebenen Testwert als BSTR aus und kennzeichnet ihn in Konsole und
COM.Activation (`reportedVersion`, `versionOverride`). Ohne Vorgabe bleibt die Produktversion erhalten.
Embedding, Registry-Befehle, Probe, fehlendes --excel, fehlende/doppelte Werte und andere Versionswerte
werden abgelehnt. Auch die native Host-API verhindert eine Vorgabe bei automatischer Aktivierung.

Zwei neue Testfälle prüfen diese Grenzen und einen echten x86-Prozessübergang mit Version 16.0,
richtiger Protokollierung und Shutdown. Sie registrieren weiterhin nur die eigene Diagnose-CLSID
flüchtig in der Klassentabelle; keine produktive Excel-Registry/-Klassenfabrik wird verwendet.
Die Publish-Prüfung prüft zusätzlich die CLI-Ablehnung außerhalb des manuellen Excel-Modus.
Belege: `artifacts/test-0.1.5-results.txt`, `artifacts/self-contained-0.1.5-results.txt`.
Der nächste Zieltest muss klären, ob der Wert 16.0 andere EMS-Aufrufe auslöst.

## Version-Eigenschaft ab 0.1.4

Zielbefund aus `20261215_46296_8aeb83e6f0624b428792129b602b2daf_0.jsonl`:
0.1.4, Sitzung 91, manueller erhöhter Diagnosehost. Am 15.12.2026 um 15:58:22 wird ein Objekt
erfolgreich angelegt. Um 15:58:23 folgen ausschließlich `application` und `version`, jeweils mit
LCID 2048, Flags 3 und S_OK. Weitere Member-, Datei-, Konvertierungs- oder Calc-Start-Ereignisse
enthält diese Datei nicht. Der Host wird um 15:58:55 mit ConsoleCancel geordnet beendet.
Damit ist der erfolgreiche Verbindungs-/Eigenschaftszugriff auf dem Ziel nachgewiesen, aber kein Export.
Ob EMS nach dem Versionswert einen anderen Pfad nimmt oder den Vorgang beendet, bleibt offen.
Ohne weiteren Befund wird weder eine höhere Excel-Version vorgegeben noch ein Export als erfolgreich markiert.

Das bereitgestellte Log `20261215_74896_840e50bf29df48d2b32701dd1f0d547f_0.jsonl` wurde gelesen.
Es stammt vom manuellen erhöhten 0.1.3-Host in Sitzung 91. Zwei Objekte werden erfolgreich angelegt;
zweimal liefert Application (DISPID 148, Flags 3) S_OK. Anschließend schlägt jeweils `version` mit
LCID 2048/0/9 fehl. Weitere Member werden nicht angefragt. Heartbeats zeigen aktive Objekte;
die Datei enthält keinen Shutdown. Die QueryInterface-Ablehnungen verhindern die beobachteten
erfolgreichen Application-Aufrufe nicht und werden nicht pauschal als fehlende EMS-Interfaces gedeutet.

0.1.4 implementiert Version als schreibgeschützte Zeichenfolge der tatsächlichen Wrapper-Version.
Die erweiterten Prozessproben prüfen alle drei beobachteten LCIDs, gemischte Groß-/Kleinschreibung,
PROPERTYGET und METHOD|PROPERTYGET, VT_BSTR und exakten Inhalt, Freigabe mit VariantClear sowie
abgelehnte Schreibzugriffe/Argumente. Die weiterhin 50 Testfälle schließen beide COM-Prozessproben ein.
Belege: `artifacts/test-0.1.4-results.txt`, `artifacts/self-contained-0.1.4-results.txt` und
`artifacts/ems-0.1.3-member-events.jsonl` (nur ausgewählte Clientanforderungen, keine Profilinformationen).
Der nächste Zieltest muss klären, wie EMS den Versionswert verwendet und welche Member folgen.

## CurVer und Diagnosefenster ab 0.1.2

Neu in 0.1.3: Der EMS-Screenshot belegt Fehler 36 beim Zugriff auf `application` in
`n_cst_sendto.of_connecttoexcel`, Zeile 72. Die Eigenschaft wird jetzt ohne Beachtung der
Groß-/Kleinschreibung aufgelöst und liefert als VT_DISPATCH dasselbe Objekt mit eigener Ergebnisreferenz.
Die erweiterte COM-Probe prüft PROPERTYGET und METHOD|PROPERTYGET, IUnknown-Identität,
erneute Namensauflösung auf dem Rückgabeobjekt, VariantClear, Schreibschutz, Argumentfehler und
unbekannte Parameternamen. PROPERTYPUT-Prüfungen verwenden gültige benannte Argumente; andernfalls
lehnt schon der Standard-Marshaler die Anfrage ab. Unbekannte Member bleiben abgelehnt.
Belege: `artifacts/test-0.1.3-final-results.txt` und `artifacts/self-contained-0.1.3-results.txt`.
Die Anzahl der Testfälle bleibt 50; die bestehenden beiden COM-Prozessprüfungen sind erweitert.
EMS-Export und weitere Member sind noch nicht abgenommen.

Der neue Procmon-Mitschnitt zeigt zwei erfolglose EMS-Abfragen von `Excel.Application\CurVer`,
ohne Wrapper-Aktivierung. Die Excel-Testregistrierung ergänzt diesen Standardwert mit
`Excel.Application.16` und dessen `CLSID`-Zuordnung. Das ursprüngliche Backup umfasst alle fünf
geänderten Werte. Schema 2 kennzeichnet die erweiterte Registrierung; alte Backups ohne Schemafeld
werden als Schema 1 weiterhin geprüft und wiederhergestellt. Eine noch aktive alte Excel-Registrierung
muss vor der neuen Registrierung wiederhergestellt werden. Ihr Originalbackup wird nicht erweitert.

Neue Prüfungen decken Versionszuordnung, vorhandene Originalwerte, HKCU-Konflikte, eine alte JSON-
Backupdatei samt Integritätsprüfung und unveränderter Aufbewahrung, Timeoutgrenzen und geordnetes
Beenden ohne Client ab. COM-Testprozesse verwenden jeweils ein eigenes Logverzeichnis, damit
wiederverwendete Windows-PIDs keine historischen Logs in die Auswertung einbeziehen.

Manuelle Diagnose wartet standardmäßig 600 Sekunden; automatische Aktivierung weiterhin 30 Sekunden.
Nur `--diagnose` akzeptiert `--idle-timeout-seconds 1..3600`. Aktivierung protokolliert Timeout,
Benutzer-SID, EXE und Thread; Heartbeat und Shutdown enthalten Clientzähler und Beendigungsgrund.
Der Shutdown-Test sendet WM_QUIT an den STA-Thread; er simuliert keinen physischen Strg+C-Tastendruck.

Belege: `artifacts/test-results.txt` (50/0), `artifacts/self-contained-0.1.2-results.txt`
(Self-contained-CLI, Konvertierung, x86-COM-Probe und Shutdown), `artifacts/ems-curver-failure.csv`.
Keine produktive Registry geändert. 0.1.2 ist hier noch nicht als signiertes Release gebaut;
EMS-Erkennung und tatsächlicher Methodenaufruf müssen auf dem Ziel erneut geprüft werden.
Der Anwender hat für 0.1.1 erfolgreiche Registrierung, Installation und einen Administrator-Probelauf
gemeldet; dies ersetzt keine vollständige Abnahme des neuen Stands.

## Administrator-Diagnose ab 0.1.1

Für den Zielrechner mit Administrator-Testkonto wurde ein expliziter manueller Host-Modus ergänzt:
`--diagnose --allow-elevated-diagnostics`. Kein automatisches UAC, keine Registrierung, kein Export/Calc.
Embedding und andere CLI-Befehle akzeptieren den Schalter nicht. Getrennte Modi und tatsächlicher
Erhöhungszustand erscheinen im Aktivierungslog. Version wurde auf 0.1.1 gesetzt.

Zusätzlich zu den 43 bisherigen Prüfungen bestehen die Modusprüfung mit simuliert erhöhtem Token und
eine echte COM-Prozessprobe mit dem manuellen Diagnoseprofil. Diese Prozessprobe lief hier mit normalem
Benutzertoken; sie ersetzt nicht den noch ausstehenden Test mit tatsächlich erhöhtem Administrator auf
dem Zielrechner. Der CLI-Test prüft außerdem die Ablehnung des Schalters bei `-Embedding`.
Beleg: `artifacts/published-admin-diagnostics-results.txt`.

Die Windows-x86-Runtime-Pakete 10.0.16 sind inzwischen im lokalen Cache vorhanden. Self-contained-Publish
von 0.1.1 war erfolgreich. Der anschließende SignTool-Aufruf wählte das richtige Zertifikat, lieferte aber
innerhalb von 30 Sekunden kein Ergebnis und wurde beendet. Staging blieb als `.incomplete-...` erhalten;
kein signiertes 0.1.1-Release finalisiert. Ein neuer Release-Build muss lokal mit verfügbarer Signierumgebung
ausgeführt werden. Die unten dokumentierte Downloadblockade beschreibt den vorherigen Stand.

Der Self-contained-Payload wurde zusätzlich mit dem CLI-Smoke-Test kopiert und ausgeführt: Konvertierung,
Diagnosepaket, manuelles Diagnoseprofil, erweiterte COM-Probe und Shutdown erfolgreich. Diese interne Kopie
verwendet den noch nicht final signierten Staging-Payload und ist kein auslieferbares signiertes Release.
Beleg: `artifacts/self-contained-admin-diagnostics-results.txt`.

## Ergänzter Funktionsumfang und aktuelle Prüfung

SDK 10.0.405, x86-Prozesse auf Windows, Standardbenutzer. Neu geprüft:

- Vollständiger RegistrationCoordinator mit In-Memory-Registry und echten, dauerhaft geschriebenen
  Backup-Dateien: Übernahmeschutz, Readback/Prüfsumme, minimale Wertänderungen, exakte Originalwerte,
  Wiederholungsregistrierung mit unveränderter erster Backup-ID, Eigentümerschaft und Restore.
- Dauerhaftes Installationsjournal vor der ersten Registry-Mutation; unterbrochene Installation ohne
  Besitzerkennung behält das Originalbackup. Erkennbarer alter Wrapper-Zustand ohne Journal wird abgelehnt.
- Backup-Schreibfehler, beschädigter Readback, verweigerte Schutzprüfung, Auditfehler vor Änderungen,
  Rollback nach Auditfehlern und nach fehlgeschlagenem separatem Verifikationsclient.
- HKCU-Zweige verdecken HKLM vollständig; kein erfundener wertweiser Fallback. CurVer und Zyklen,
  InprocServer32-/TreatAs-/AppID-Dienstkonflikte werden geprüft.
- UAC-Argumentgrenzen, Übernahme der ursprünglichen SID und Abbruchcode 1223 über einen simulierten
  Starter. Andere Benutzerprofile sind durch API-Guards ausschließlich lesbar. Reale UAC-Dialoge und
  andere Benutzerkonten wurden nicht verwendet.
- Interaktives Installationsangebot mit expliziter Zustimmung, Ablehnung, EOF und nichtinteraktivem Start;
  nur die Zustimmung ruft den Installationsablauf auf. Kein echter UAC-Dialog in diesen Tests.
- ACL-Policy gegen Benutzer-Schreibrechte und löschbare Elternverzeichnisse anhand von SecurityDescriptor-
  Objekten; keine administrativen ACLs am Zielrechner geändert.
- Log-Rückfallausgabe bei I/O-Fehler, verpflichtendes Audit und Calc-Start-Ereignis.
- Calc-Handoff an einen echten, separat gestarteten Testpeer: Argumente, Unicode-/Leerzeichenpfad,
  Benutzer-SID, Windows-Sitzung und fertiggestellte, lesbare XLSX. Fehlender Calc-Start lässt die Datei
  erhalten. Kein echtes LibreOffice gestartet und keine Anzeige in Calc geprüft.
- COM-Prozessgrenze zusätzlich mit BSTR, SAFEARRAY(VARIANT), optionalem VT_ERROR-Parameter,
  VT_EMPTY, benanntem Argument und PROPERTYPUT-Flags; unbekannte IID/Typinformationen korrekt abgelehnt.
  Protokollierte Zell-/Argumentwerte bleiben bei Standardkonfiguration ausgeschaltet.

Separates PowerShell-Prüfprogramm `Install/Test-ReleaseTools.ps1`: tatsächlicher nativer Argument-Roundtrip
mit leeren Argumenten, Quotes, Unicode und Backslashes; Zeitlimit beendet nur den eigenen Testprozess;
ein Exitcode 7 führt zum Fehler. Rohprotokoll: `artifacts/release-tools-results.txt`.
Alle Install-PowerShell-Dateien wurden syntaktisch geprüft. Der Installer wurde nicht erhöht ausgeführt.

Der neu veröffentlichte framework-dependent Build wurde zusätzlich mit `scripts/Test-Published.ps1`
geprüft, einschließlich `--resolve-registration` mit erwarteter Ablehnung der unregistrierten Kopie,
`/automation -Embedding`, erweitertem `--probe` und geordnetem Shutdown. Aktuelle Belege stehen in
`artifacts/test-results.txt` und `artifacts/published-smoke-results.txt`.

Self-contained-Restore erneut versucht: weiterhin NU1301, NuGet.org durch `127.0.0.1:9` nicht erreichbar.
Für die lokalen Cache-Builds wurde das Netzwerk-Audit ausdrücklich ausgeschaltet (`-p:NuGetAudit=false`);
das ist kein Nachweis aktueller Vulnerability-Daten. Das normale Release-Skript schaltet das Audit nicht aus.
Anschließender Build ohne Compilerwarnungen, framework-dependent Publish erfolgreich.

Der neue `Install/Install-Release.ps1` kopiert zunächst in private Administratoren-/SYSTEM-Staging-Pfade
mit Eigentümer bereits bei Dateierstellung. Erst verifizierte Inhalte erhalten Benutzer-Leserechte.
Native ACL-Erstellung und privilegierte Installation sind nicht geprüft. `Test-IsolatedRegistry.ps1`
ist implementiert und opt-in, hier aber ausdrücklich nicht ausgeführt. Alle operativen Restpunkte stehen
in [ACCEPTANCE.md](ACCEPTANCE.md); EMS-Datei, EMS-Aufrufsequenz, echte Calc-Anzeige, RDP-/UAC-Kontowechsel
und vollständige Signierung bleiben offen.

## Vorheriger Prüflauf und Details

Die folgenden Abschnitte dokumentieren den ursprünglichen Stand mit SDK 10.0.404 und die erste
Erweiterung auf SDK 10.0.405. Die aktuellen Ergebnisse und Grenzen stehen oben.

## Umgebung und Nachweise

Windows, Standardbenutzer mit gefiltertem Administratortoken, .NET SDK 10.0.404.
Die Prüfprogramme laufen als x86-Prozesse auf der installierten .NET-10-x86-Runtime.
LibreOffice wurde nicht gefunden. EMS.EXE und die originale 1.824-Byte-Musterdatei sind nicht vorhanden.
Es wurden synthetische Dateien nach dem beschriebenen Format verwendet.

```powershell
dotnet build o365ComWrapper.slnx -m:1
dotnet run --project tests/o365ComWrapper.Tests
dotnet publish o365ComWrapper/o365ComWrapper.csproj -c Release -r win-x86 --self-contained false -o artifacts/publish/win-x86-framework-dependent
.\scripts\Test-Published.ps1
```

Build und Release-Publish erfolgreich ohne Compilerwarnungen. Rohprotokolle:
`artifacts/test-results.txt`, `artifacts/published-smoke-results.txt` und
`artifacts/no-arguments-status.txt`. Fixtures, erzeugte XLSX und Logdateien bleiben unter `artifacts/tests`.
Letzter erfolgreicher CLI-Test: `artifacts/cli-smoke/0ab7f17765eb4d3ab9bd4061a3eb8890`.

Der parallele Solution-Build endete in dieser Umgebung ohne konkrete Compilerdiagnose fehlerhaft.
Der abschließend erfolgreiche Build verwendet `-m:1` (ein Build-Prozess); Tasks und Build-Skript sind
entsprechend eingestellt. Das Diagnoseprotokoll des erfolgreichen Builds liegt unter `artifacts/solution-build.log`.

## Automatisierte Prüfabdeckung

| Bereich | Geprüft |
|---|---|
| Zielarchitektur | IntPtr.Size=4 im tatsächlichen Testprozess |
| EMS-Musterformat | Kopfzeile und Datensatz mit jeweils 39 Nutzspalten plus leerem Endfeld |
| Parser | Umlaute, Pipe im Text, leere Werte, escaped Quotes, eingebettetes CRLF, nicht geschlossene/falsch positionierte Quotes |
| Zeilenvalidierung | Inkonsistente Feldzahl mit physischer Zeilennummer auch nach mehrzeiligen Feldern |
| Endspalte | Entfernung nur bei durchgängigem Delimiter; echte leere Nutzspalte bleibt erhalten |
| Texttreue | LS1192015, 24-67152, 060205*Laugen, 00:00, deutsches Datum, 723,34, 001, Leerzeichen, Umlaute, CRLF und wörtliche SpreadsheetML-Escapes |
| Formelschutz | `=`, `+`, `-`, `@` bleiben inlineStr; keine Formel-Elemente im XLSX |
| XLSX | ZIP/XML vollständig erneut eingelesen; Zelltypen und Werte geprüft; Open XML SDK 3.3.0 Schema-/Paketvalidator ohne Fehler |
| Tabellenansicht | Kopfzeile, Autofilter, eingefrorene Zeile und Breitenlimit im erzeugten Worksheet geprüft |
| Explizite Typen | de-DE Decimal/Date, Headerausnahme, Ablehnung ungültiger typisierter Werte |
| Fehlergrenzen | Fehlende BOM, ungerade UTF-16-Bytelänge, XML-ungültige Zeichen, Zelllimit, Größenlimit, fremder Eingabepfad, unsichere Konfiguration |
| Dateioperationen | Quelle bytegleich, parallele Exporte mit getrennten Namen, keine temporären Reste |
| Readiness | Freigabe einer zunächst gesperrten Datei wird abgewartet; dauerhafte Sperre endet innerhalb des Zeitlimits |
| Registry-Kern | Leerer Ausgangszustand einschließlich Entfernen neuer Schlüssel, fremde Originalwerte mit binären Rohdaten/Typen, Originalbackup bei Wiederholung |
| Registry-Fehler | Beschädigte Backup-Prüfsumme, Teilfehler mit Rollback, ausdrücklich gemeldetes unvollständiges Rollback, Fremdänderung vor Restore, fremde Werte in bestehendem Schlüssel bleiben erhalten |
| Logs | Aufbewahrung, Rotation, Größenlimit, übergroßes Ereignis, gültiges JSON und getrennte Dateien paralleler Logger |
| COM | Native IClassFactory/IDispatch über zwei echte x86-Prozesse, QI-Logs, GetTypeInfoCount=0, unbekannte Namen und DISPIDs mit passenden HRESULTs, Freigabe und Serverende |

Registry-Tests verwenden ausschließlich IRegistryStore mit einem In-Memory-Backend. Der COM-Test
veröffentlicht nur die eigene Diagnose-CLSID in der laufenden COM-Klassentabelle mit CoRegisterClassObject.
Es wurden **keine persistenten COM-Registry-Einträge geschrieben und keine Excel-Registrierungen übernommen**.
QI-/GetIDsOfNames-/Invoke-Logs werden beim Prozessgrenzentest anhand der tatsächlichen Server-PID geprüft.

## Veröffentlichte EXE

Der zusätzliche CLI-Test kopiert das Paket in einen neuen Workspace-Unterordner und ändert nur dort die
Konfiguration für isolierte Fixtures/Ausgaben/Logs. Er prüft:

- `--validate-settings` und `--status` ohne UAC.
- `--convert --no-open` mit Unicode-/Leerzeichenpfad, 2 Zeilen und 39 Spalten, unveränderter Quelle.
- `--diagnostic-package --include-logs` erzeugt ein ZIP.
- Unbekannte CLI-Option und `RequireBackup=false` liefern Exitcode 2.
- Tatsächlichen EXE-Start mit `/automation -Embedding`, eigenen x86-Client mit `--probe` und
  Serverende nach Freigabe/Leerlauf mit Exitcode 0.

Der Start ohne Argumente wurde zusätzlich bei umgeleiteter Eingabe geprüft: ausschließlich Status,
Exitcode 0, kein Installationsdialog. VS-Code-JSON-Dateien wurden syntaktisch eingelesen;
der VS-Code-Debugger selbst wurde nicht gestartet.

Die Prüfungen fanden einen CRLF-Verlust durch XML-Zeilenumbruchnormalisierung und eine zu strenge
Lebensdauerprüfung von Klassenfabrikreferenzen. Beides wurde korrigiert und erneut geprüft.
Beim PowerShell-Test musste zusätzlich das Prozesshandle früh gehalten werden, damit Windows PowerShell
den Exitcode nach dem asynchronen Start zuverlässig bereitstellt.

## Fehlgeschlagen oder noch nicht ausgeführt

Self-contained-Publish wurde versucht, scheiterte mit NU1301: die fehlenden Windows-x86-Runtime-Pakete
konnten wegen gesperrtem NuGet-Zugriff (`127.0.0.1:9`) nicht heruntergeladen werden.
Vorhanden ist nur das erfolgreich geprüfte **framework-dependent** Paket. Das Self-contained-Kommando
und der Build-Task sind vorbereitet; eine erfolgreiche eigenständige Runtime-Auslieferung wird nicht behauptet.

Nicht ausgeführt:

- Administrative Installation unter Program Files (x86), ProgramData-ACLs, UAC-Abbruch oder Konto-Wechsel.
- Native schreibende Registry-Integration, Office-Übernahme, echtes Backup/Restore oder Rollback unter HKLM.
- Aktivierung durch den COM Service Control Manager nach installierter LocalServer32-Registrierung.
- EMS-Export, Ermittlung spezieller Excel-IIDs oder vollständiger Methoden-/Rückgabeobjektsequenzen.
- LibreOffice-Prozessstart oder visuelle Kontrolle in Calc; keine Aussagen über korrekt angezeigte Endergebnisse.
- Gleichzeitige Windows-/RDP-Benutzersitzungen, Terminalserver-Konfiguration oder Dauer-/Lastbetrieb.
- Aufbewahrung und Fehlerverhalten administrativer Logs unter realen ACLs sowie ein Dateisystemfehler
  während des dauerhaften Backupschreibens.

## Nächste Abnahme

Auf isoliertem Windows-Testsystem als Administrator das Paket und die Konfiguration geschützt installieren;
Status auch als tatsächlicher EMS-Benutzer prüfen. Registrierung zunächst mit eigener Diagnose-CLSID
testen, inklusive Backup/Restore, UAC-Abbruch und Kontowechsel. Erst anschließend die ausdrücklich
gewählte Excel-Testübernahme verwenden. Als Standardbenutzer den echten EMS-Export starten und die
erste fehlende Interface-/Methodenanforderung auswerten. Den Vertrag schrittweise anhand tatsächlicher
Aufrufe ergänzen; jeder neue Schritt kann weitere Anforderungen sichtbar machen.
Abnahme erst nach komplettem EMS-Export ohne COM-Fehler und Prüfung aller Werte in LibreOffice Calc.

## SDK-Update und signierter Release-Build

Nach Installation von SDK 10.0.405 wurde global.json angepasst (latestPatch in derselben Feature-Linie).
`Install/Build-Release.ps1` wurde mit dem Codesigning-Fingerabdruck
880D15EC20A7084AEA80EF86ED47DEEEDC6B3F70 angelegt. Der Release-Build und alle 23 Tests mit SDK 10.0.405
waren erfolgreich; NU1900 meldete nicht erreichbare NuGet-Auditdaten. Anschließend scheiterte der
Self-contained-Restore mit NU1301 am weiterhin gesperrten NuGet-Zugriff. Das notwendige Runtime-Paket
ist mit diesem SDK Microsoft.NETCore.App.Runtime.win-x86 10.0.16.

Zusätzlich geprüft: Syntax beider Install-Skripte, SDK-/Zertifikats-/SignTool-Voraussetzungen,
Dateikatalog-Erstellung, Validierung nach Verzeichnisumbenennung und Erkennung einer veränderten JSON-Datei.
Ein separater SignTool-Versuch auf einer Kopie der bisherigen EXE wählte das korrekte Zertifikat aus,
lieferte jedoch nach längerer Wartezeit kein Ergebnis und wurde beendet. Die tatsächliche private
Schlüsseloperation und Zeitstempelsignierung sind damit nicht erfolgreich nachgewiesen.
Es wurde kein neues signiertes Release als fertig ausgegeben. Details und Aufruf: `Install/README.md`.
