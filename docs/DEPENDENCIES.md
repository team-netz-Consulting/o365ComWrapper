# Abhängigkeiten und Lizenzen

Produktionsanwendung: keine zusätzlichen NuGet-Pakete. Parser und SpreadsheetML-Schreiber sind Projektcode.
ZIP/XML verwenden System.IO.Compression und System.Xml aus .NET, keine Office-Komponenten.
.NET-Runtime/-Bibliotheken: MIT und zugehörige Drittanbieterhinweise, siehe
[dotnet/runtime LICENSE](https://github.com/dotnet/runtime/blob/main/LICENSE.TXT).
Die self-contained Auslieferung enthält die Runtime-Lizenz-/ThirdPartyNotices-Dateien; diese mitliefern.

Nur Tests: [DocumentFormat.OpenXml 3.3.0](https://www.nuget.org/packages/DocumentFormat.OpenXml/3.3.0),
MIT ([Lizenz](https://github.com/dotnet/Open-XML-SDK/blob/main/LICENSE)), mit
DocumentFormat.OpenXml.Framework 3.3.0 (MIT) und System.IO.Packaging (MIT).
Konkrete transitive Versionen und Prüfsummen stehen in tests/o365ComWrapper.Tests/packages.lock.json.
Der SDK-Validator prüft echte erzeugte XLSX unabhängig vom eigenen ZIP/XML-Schreiber.
Die Testpakete werden nicht in die Produktions-EXE übernommen.

Windows COM/Registry/User32 sind Betriebssystem-APIs. LibreOffice ist eine externe, vom Betreiber
bereitzustellende Anwendung und wird nicht mit diesem Projekt ausgeliefert.
