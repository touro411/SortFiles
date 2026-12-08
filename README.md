# Dateisortierer für Windows

Der Dateisortierer durchsucht den gewählten Quellordner samt Unterordnern und sortiert die Dateien nach Kategorie, Jahr und Monat. Für Dateien vom Juli 2025 sieht die Zielstruktur beispielsweise so aus.

```text
Quellordner\
├── Bilder\2025\07\Urlaub.jpg
├── Videos\2025\07\Ausflug.mp4
├── Dokumente\2025\07\Rechnung.pdf
└── Andere\2025\07\Archiv.zip
```

## Mit der Oberfläche starten

1. Doppelklicke auf **Start.cmd** und bestätige die Windows-Abfrage der Benutzerkontensteuerung (UAC). Die CMD-Datei fordert beim Start Administratorrechte für den lokalen Sortierdienst an. Ob Windows einen Dialog zeigt, hängt von den UAC-Einstellungen und den bereits vorhandenen Rechten ab.
2. Füge in Chrome einen lokalen Pfad wie **D:\Sammlung**, einen Netzlaufwerkspfad wie **Z:\Musik** oder einen UNC-Pfad wie **\\Server\Freigabe\Musik** ins Feld **Quellordner** ein. Auch die Anführungszeichen aus „Als Pfad kopieren“ sind zulässig. Alternativ öffnet **Ordner auswählen …** einen Dialog direkt vor der Seite. Unter **Laufwerke** findest du die verbundenen Laufwerke. Über **Standardordner** öffnest du direkt Dokumente, Downloads, Desktop, Bilder, Musik oder Videos deines Windows-Kontos. Öffne bei Bedarf einen Unterordner und bestätige mit **Diesen Ordner übernehmen**.
3. Aktiviere bei Bedarf **Kopieren**, damit die Originale an ihrem Platz bleiben. Prüfe mit **Vorschau anzeigen** die Zielpfade und bestätige anschließend **Dateien verschieben** oder **Dateien kopieren**.
4. Über **Sitzung beenden** schließt du den lokalen Dienst. Wenn du nur das Browserfenster schließt, beendet er sich nach 30 Minuten ohne Anfrage.

Voraussetzungen sind Windows, Windows PowerShell 5.1 und Google Chrome. Belasse die Programmdateien zusammen in einem Ordner. Die Webseite und der Sortierdienst laufen auf deinem Rechner.

Beim Start übernimmt das Programm die verbundenen Netzlaufwerke der aufrufenden Windows-Sitzung. Bei der Auswahl eines solchen Laufwerks zeigt das Pfadfeld anschließend die zugehörige UNC-Adresse. Für Netzwerkordner braucht das bei der UAC-Abfrage verwendete Konto Lesezugriff und zum Verschieben auch Schreib- und Löschrechte auf der Freigabe.

## Duplikate suchen und löschen

Wähle oben neben **Dateisortierer** die **Duplikatsuche**. Beide Werkzeuge verwenden denselben Quellordner und dieselbe Ordnerauswahl. Mit **Duplikate suchen** prüfst du den Ordner samt Unterordnern. Das Werkzeug vergleicht zunächst die Dateigröße und anschließend bei gleich großen Dateien den SHA-256-Hash des Inhalts.

Die Duplikatsuche überspringt typische Webdateien anhand ihrer Endung, darunter HTML, PHP, CSS, JavaScript und Vorlagen wie Twig. So bleiben inhaltsgleiche Kopien in verschiedenen Website-Ordnern erhalten. Die vollständige Liste steht unter `$webEndungen` in [Dateipruefung.psm1](./Dateipruefung.psm1).

In der Vorschau ist pro Gruppe der alphabetisch erste Pfad zum **Behalten** vorausgewählt. Wähle einen anderen Dateipfad oder **Alle Dateien dieser Gruppe behalten**, wenn jede Kopie an ihrem Platz bleiben soll. Die Vorschau zeigt die Anzahl und Gesamtgröße der zum Löschen markierten Kopien für deine aktuelle Auswahl.

Erst mit **Angezeigte Kopien löschen …** und deiner Bestätigung entfernst du die markierten Kopien endgültig. Vor dem Löschen prüft das Werkzeug die Inhalte erneut. Hat sich die ausgewählte Datei geändert oder fehlt sie, wird die gesamte Gruppe übersprungen. Das Ergebnis nennt gelöschte und übersprungene Dateien sowie Fehler.

Du kannst auch direkt mit `.\delete_duplicates.ps1` in die Duplikatsuche einsteigen. Mit `-InitialPath 'D:\Sammlung'` belegst du den Quellordner vor.

## Office-Dokumente mit IONOS sortieren

1. Öffne **Dateisortierer (Office)** und wähle den Quellordner. Der Sortierer durchsucht auch dessen Unterordner und berücksichtigt unter anderem Word-, Excel-, PowerPoint-, OpenDocument- und PDF-Dateien.
2. Gib deinen **IONOS API-Token** ein und klicke auf **Office-Vorschau anzeigen**. Als Modell ist [Qwen3.5‑9B](https://docs.ionos.com/cloud/ai/ai-model-hub/models/llms/qwen3-5-9b) voreingestellt. Nach der ersten erfolgreichen Vorschau bleibt der Token für die laufende Sitzung im Arbeitsspeicher. Wenn du einen neuen Token eingibst, wird er nach erfolgreicher Vorschau übernommen. IONOS erhält die Dateinamen zur Zuordnung. Die Option **Dokumentinhalt zur Sortierung verwenden** übermittelt zusätzlich bis zu 2.000 Zeichen je lesbarer Datei.
3. Aktiviere bei Bedarf **Kopieren** und erstelle eine Office-Vorschau. Prüfe die Zielpfade und bestätige die Aktion. Unter `Officedokumente` stehen die Kategorien `Rechnungen`, `Vermietung`, `Nebenkostenabrechnungen`, `Finanzamt`, `Vertraege` und `Sonstige`, jeweils mit einem Jahresordner. Ein Beispiel ist `Officedokumente\Rechnungen\2025\2025-03-14_Stromrechnung.pdf`.

Für den Jahresordner und den Datumspräfix zählt **Inhalt erstellt** aus den Dokumentmetadaten, sofern Windows einen Wert liefert. Sonst zählt das **Änderungsdatum**. Für die Bezeichnung wird der bisherige Dateiname verwendet. Ist ein Zielname bereits belegt, ergänzt der Sortierer eine laufende Nummer.

Die Inhaltsoption unterstützt unter anderem DOCX, XLSX, PPTX, OpenDocument und CSV. PDFs mit Textschicht werden auf den ersten drei Seiten gelesen, wenn `pdftotext.exe` im Windows-Suchpfad oder in der Standardinstallation von Git für Windows verfügbar ist. Bereits einsortierte Dateien können mit einem lesbaren Auszug erneut bewertet werden.

Mit **Lokale OCR für gescannte PDFs** kannst du zusätzlich die Windows-Texterkennung einschalten. Sie liest bis zu drei Seiten für die Zuordnung. IONOS erhält nur den Dateinamen und den Textauszug. Windows benötigt eine installierte OCR-Sprache für das Benutzerprofil. Bei Dateien ohne lesbaren Auszug entscheidet der Dateiname.

Mit **OCR-Textschicht dauerhaft speichern** kannst du Text in gescannten PDFs nach der Vorschau markieren und durchsuchen. Dazu wird das ganze PDF nach deiner Bestätigung lokal verarbeitet. Der Sortierer überprüft die Textschicht mit `pdftotext`. Beim Kopieren landet sie in der Zielkopie, beim Verschieben ersetzt die OCR-Version das Original ohne Sicherung. PDFs mit vorhandenem Text oder digitaler Signatur werden von der dauerhaften OCR ausgenommen. Das Ergebnis nennt die Anzahl der gespeicherten Textschichten und mögliche Fehler.

Manche Scanner speichern Bildseiten mit Strukturmarkierungen. Für solche Scans unterstützt die dauerhafte OCR ab OCRmyPDF 17.1 auch dann eine Texterkennung, wenn das PDF als getaggt gekennzeichnet ist.

Für das dauerhafte Speichern benötigst du OCRmyPDF ab Version 14.4.0 mit Tesseract und den Sprachdaten **Deutsch (deu)** und **Englisch (eng)**. Die [Windows-Installationsanleitung von OCRmyPDF](https://ocrmypdf.readthedocs.io/en/latest/installation.html#installing-on-windows) beschreibt die Einrichtung. Das Webtool findet OCRmyPDF im Windows-Suchpfad und am üblichen uv-Installationsort `%USERPROFILE%\.local\bin`. Starte nach der Installation das Webtool neu.

Mit `& 'C:\Program Files\Tesseract-OCR\tesseract.exe' --list-langs` kannst du die Sprachdaten bei einer Standardinstallation prüfen. Fehlt Deutsch, installiere das deutsche Sprachpaket für Tesseract oder ergänze [deu.traineddata aus dem offiziellen Tesseract-Projekt](https://github.com/tesseract-ocr/tessdata_fast/blob/main/deu.traineddata) im `tessdata`-Ordner deiner Installation.

## Direkt mit PowerShell sortieren

Öffne Windows PowerShell im Skriptordner. Ersetze den Beispielpfad durch deinen Quellordner. Der erste Aufruf zeigt die Vorschau, der zweite verschiebt die Dateien. Mit `-Kopieren` erstellst du stattdessen Kopien in der Zielstruktur.

```powershell
.\Sortiere-Dateien.ps1 -Quellordner 'D:\Sammlung' -WhatIf
.\Sortiere-Dateien.ps1 -Quellordner 'D:\Sammlung'
```

Falls die Ausführung lokaler Skripte deaktiviert ist, kannst du sie für das aktuelle PowerShell-Fenster mit `Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned` erlauben. Auf verwalteten Geräten haben Gruppenrichtlinien Vorrang. [Microsoft-Dokumentation zu Ausführungsrichtlinien](https://learn.microsoft.com/de-de/powershell/module/microsoft.powershell.core/about/about_execution_policies?view=powershell-5.1)

## Sortierregeln

- **Bilder** umfassen unter anderem JPG, PNG, HEIC und Kamera-Rohbilder wie RAW, DNG, NEF und CR3.
- **Videos** umfassen unter anderem MP4, MOV, AVI und MKV.
- **Dokumente** umfassen unter anderem PDF, Word-, Excel-, PowerPoint- und OpenDocument-Dateien sowie TXT, Markdown, CSV und RTF.
- **Audiodateien** wie MP3, WAV, FLAC, M4A und OGG bleiben in ihrem bisherigen Ordner. Der Sortierer erkennt sie an der Dateiendung.
- **Andere** nimmt Dateien mit unbekannter Endung und Dateien ohne Endung auf. Die vollständigen Endungslisten stehen im [Sortierskript](./Sortiere-Dateien.ps1).
- Die Groß- und Kleinschreibung der Dateiendung spielt keine Rolle. Beide Werkzeuge überspringen beim Durchsuchen symbolische Links, Verzeichnisverbindungen und die eigenen Programm- und Anleitungsdateien am Installationsort.
- Bei Videos bestimmt das Feld **Medium erstellt** aus den Windows-Dateidetails den Jahres- und Monatsordner. Fehlt es, gelten wie bei den übrigen Dateien zuerst das **Aufnahmedatum** und dann das **Änderungsdatum**. Fehlen auch diese Angaben, verwendet das Skript das älteste verfügbare Datum aus den weiteren Datei- und Metadaten. Fehlt jedes verwendbare Datum, erscheint ein Hinweis und die Datei bleibt am Platz.
- Beim Verschieben entstehen alle vier Kategorieordner. Jahres- und zweistellige Monatsordner entstehen nach Bedarf. Auch Dateien in früheren Jahres- und Monatsordnern werden einsortiert. Leere Quellordner bleiben erhalten.
- Ist der Zielname belegt, erhält die hinzukommende Datei einen Zusatz wie `Rechnung (1).pdf`. Bei einem erneuten Lauf zählt das Skript bereits richtig einsortierte Dateien und lässt sie am Platz.
