# Auswertung von Downloads/logfile.csv

## Vergleichstrace Logfile_mitWrapper.CSV, 16:15–16:16 Uhr

Datei aus dem Dokumente-Ordner, 43.812.869 Byte, kopiert am 15.12.2026 um 16:16:56.
EMS.EXE PID 12332 erstellt die Exportdatei auch im Wrapper-Versuch:
16:16:22,2567505 schreibt 2 Byte, 16:16:22,2568915 weitere 926 Byte und
16:16:22,2586396 weitere 1.188 Byte. CloseFile folgt um 16:16:22,2586651.
Die Gesamtlänge entspricht mit 2.116 Byte dem neuen echten Excel-Referenzlauf; Bytegleichheit
ist ohne die Originaldateien nicht nachgewiesen. Der Procmon-Mitschnitt zeigt keine Wrapper-Zugriffe
auf diese HTML-Datei. Deshalb liegt der fehlende Import hinter der Dateierstellung; die Hypothese,
EMS schreibe wegen der Wrapper-Version keine Datei, ist für diesen Lauf widerlegt.

o365ComWrapper.exe PID 74020 lädt Dateien aus dem 0.1.4-Paket und schreibt seine Clientanforderungen
in `20261215_74020_51e678f564db481d8f878a7c8c48b69b_0.jsonl`.
Genau dieses JSONL wird für die weitere COM-Auswertung benötigt. Procmon enthält die geschriebenen
JSON-Inhalte nicht. Die bisher gelieferte Datei mit PID 46296 gehört zu einem früheren Versuch.
Auszug der Dateioperationen: `artifacts/ems-wrapper-1616-file-events.csv`.

## Weiterer Referenztrace Logfile_mitExcel.CSV, 16:08–16:10 Uhr

Datei aus dem Dokumente-Ordner, 80.954.117 Byte, kopiert am 15.12.2026 um 16:10:51.
EMS.EXE PID 10088: 148.093 Ereignisse; EXCEL.EXE PID 9604: 57.415 Ereignisse.
EMS liest um 16:09:04,3448063 erfolgreich CurVer = Excel.Application.16.
Um 16:09:45 schreibt EMS `Suchliste Arbeitsaufträge_15.12.2026_Administrator.html` im Temp-Unterordner
EMS: 2 + 926 + 1.188 = 2.116 Byte; CloseFile um 16:09:45,0033951.
Excel startet um 16:09:45,0284447 mit `/automation -Embedding` aus Office16.
Excel liest um 16:09:46,7396582 und 16:09:46,7404047 jeweils die vollständigen 2.116 Byte.
Diese Datei ist größer als das ursprüngliche 1.824-Byte-Muster; ihr Inhalt wurde nicht mitgeliefert.
Der Mitschnitt belegt einen weiteren Referenzablauf mit echtem Excel, keinen Wrapper-Export.
Weder der Rückgabewert von Application.Version noch die aufgerufenen Excel-Methoden sind darin sichtbar.
Die Hypothese einer EMS-Verzweigung anhand der Wrapper-Version 0.1.4 bleibt unbestätigt.
Auszug der relevanten Registry-/Dateioperationen: `artifacts/ems-real-excel-1610-selected.csv`.
Benötigt wird ein vergleichbarer Procmon-Mitschnitt des 0.1.4-Wrapper-Versuchs, um festzustellen,
ob dort die Exportdatei ebenfalls geschrieben wird. Es werden keine Methoden aus Dateizugriffen erfunden.

## Neuer Fehlertrace vom 15.12.2026, 14:37 Uhr

Die Datei wurde durch einen neuen Mitschnitt ersetzt: 43.991.872 Byte, Dateizeit 14:40:16.
EMS.EXE PID 87080 hat 142.997 Ereignisse; keine Wrapper-Ereignisse sind enthalten.
Die Excel-bezogenen EMS-Zugriffe beschränken sich auf diese beiden fehlgeschlagenen Schlüsselöffnungen:

| Uhrzeit | Operation | Schlüssel | Ergebnis |
|---|---|---|---|
| 14:37:08,7033880 | RegOpenKey | HKCU\Software\Classes\EXCEL.Application\CurVer | NAME NOT FOUND |
| 14:37:08,7034346 | RegOpenKey | HKCR\EXCEL.Application\CurVer | NAME NOT FOUND |

Damit ist ein konkreter fehlender Erkennungsschlüssel belegt. Anders als im Referenzlauf schlägt auch
die zusammengeführte HKCR-Abfrage fehl. Der Trace belegt noch nicht, ob EMS danach weitere Metadaten
oder Schnittstellen verlangt. Die zwei Originalzeilen liegen unter `artifacts/ems-curver-failure.csv`.

0.1.2 registriert deshalb `Excel.Application\CurVer` = `Excel.Application.16` und
`Excel.Application.16\CLSID` = `{00024500-0000-0000-C000-000000000046}`. Die Versionszuordnung folgt
dem beobachteten Office16-Referenzserver; sie besagt keine vollständige Excel-16-Kompatibilität.
CurVer verweist laut [Microsoft-Dokumentation](https://learn.microsoft.com/en-us/windows/win32/com/-version-independent-progid--key)
vom versionsunabhängigen auf den versionierten ProgID. Beide Werte werden vor Änderungen gesichert
und beim Restore mit ihren Originaltypen/-daten wiederhergestellt.

Das separate Wrapper-Protokoll von 14:12:46 bis 14:13:16 enthält nur Host-Aktivierung und zwei
QueryInterface-Einträge am Ende des bisherigen 30-Sekunden-Fensters. Keine CreateInstance-, Namens-
oder Methodenanforderung ist nachgewiesen. Die Ablehnung von IMarshal allein beweist keinen Fehler:
COM kann auf Standard-Marshalling zurückfallen. Der manuelle Host wartet ab 0.1.2 zehn Minuten
und schreibt einen ausdrücklichen Shutdown samt Clientzählern.

Nächster Zieltest: alte Testregistrierung wiederherstellen, signiertes 0.1.2 installieren und erneut
registrieren, manuellen Excel-Diagnosehost starten, EMS neu starten und „Senden an“ öffnen.
Danach zuerst Menüerkennung und tatsächliche Clientanforderungen im JSONL prüfen.

## Ursprünglicher Referenztrace mit echtem Excel

Die vom Benutzer benannte Datei wurde am 15.12.2026 gelesen: 11.504.194 Byte, 52.693 Procmon-Ereignisse
von 09:37:04,6692784 bis 09:38:08,1495504. Der Inhalt wurde ausschließlich analysiert; keine Registry verändert.

## Beobachtete Fakten

| Befund | Nachweis in der CSV |
|---|---|
| Aufrufer | EMS.EXE, PID 12736, 3.263 Ereignisse |
| Aufgelöster ProgID | Excel.Application; CLSID `{00024500-0000-0000-C000-000000000046}` erfolgreich gelesen |
| 32-Bit-Registrierungsansicht | Zugriffe auf `HKCR\WOW6432Node\CLSID\{00024500-0000-0000-C000-000000000046}` |
| Tatsächlicher Server | EXCEL.EXE, PID 30972, 45.683 Ereignisse |
| Serverstart | 09:37:18,6444746; `C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE /automation -Embedding` |
| Datei fertig geschrieben | EMS schreibt um 09:37:18,6138943 insgesamt 2 + 926 + 896 = 1.824 Byte und schließt die Datei um 09:37:18,6170132 |
| Quelldatei | `Suchliste Arbeitsaufträge_15.12.2026_Administrator.html` unter dem Benutzer-Tempordner `EMS` |
| Datei tatsächlich gelesen | EXCEL.EXE liest dieselbe Datei um 09:37:20,5077100; bestätigte Länge 1.824 Byte |
| Wrapper | Keine Ereignisse mit Prozessname oder Pfad o365ComWrapper |
| COM-Vertrag | Keine Operationen QueryInterface, GetIDsOfNames oder Invoke in dieser CSV; keine zugehörigen Argumente/DISPIDs |

Die CSV bestätigt den Referenzablauf mit echtem Excel. Sie zeichnet nicht den aktuellen fehlgeschlagenen
Versuch mit dem Wrapper auf und liefert keinen vollständigen Excel-Objektvertrag. Der spätere Dateizeitstempel
der kopierten CSV macht die darin enthaltenen Ereignisse nicht zu einer aktuellen Wrapper-Aufzeichnung.

HKCU-Abfragen mit NAME NOT FOUND wechseln in diesem Lauf erfolgreich zu HKCR. Solche einzelnen
Fehlstellen sind hier kein Nachweis eines Fehlers. Auch gelesene Office-Metadaten oder leere InprocServer32-
Schlüssel belegen nicht, dass der Wrapper diese Einträge für die EMOS-Menüerkennung nachbilden muss.
Aus Dateizugriffen wird insbesondere keine konkrete Workbooks.Open-/OpenText-Methode abgeleitet.

## Nächster benötigter Befund

Für den aktuellen Fall ist das JSONL-Protokoll des manuellen Excel-Diagnosehosts auf dem Zielrechner
erforderlich. Die bestätigte Testregistrierung verwendet Originalbackup
`337798b714564289b4c506dc8854df0f`; die frühere Diagnose-Produktregistrierung hatte ein anderes Backup.

Im neuesten Protokoll mit Excel-CLSID prüfen:

- COM.Activation: tatsächlicher Host-Modus und Erhöhungszustand.
- COM.CreateInstance/COM.QueryInterface: welche Schnittstelle ein ankommender Client anfordert.
- COM.GetTypeInfoCount/COM.GetTypeInfo, COM.GetIDsOfNames und COM.Invoke: erster abgelehnter Aufruf.
- Wenn keine Client-Anforderung erkennbar ist: neue Procmon-Aufzeichnung auf dem betroffenen Testsystem,
  einschließlich EMOS-Neustart und Menüerkennung, bei laufendem manuellen Diagnoseserver.

Die erste nicht unterstützte Anforderung wird ausgewertet und anschließend gezielt implementiert.
Ohne diesen Befund keine zusätzlichen Office-Schlüssel oder vermuteten Excel-Methoden eintragen.
