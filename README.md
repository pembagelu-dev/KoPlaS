# KoPlaS – Kolloquiumsplanung

KoPlaS unterstützt Schulen bei der Planung mündlicher Prüfungen und Kolloquien. Die Anwendung importiert Prüfungs- und Lehrkräftedaten, erstellt mit einem Solver einen Zeit- und Raumplan und ermöglicht anschließend manuelle Anpassungen in einer grafischen Oberfläche.

Die Bedienoberfläche und die Exportdokumente sind auf deutschsprachige Schulen ausgerichtet.

## Funktionen

- Import von Prüfungsdaten sowie Lehrkräfte- und Oberstufenkursdaten aus ASV-bezogenen CSV-Dateien
- Automatische Planung von Prüfungszeiten und Räumen mit CP-SAT- und MIP-Optimierung
- Machbarkeitsanalyse mit kurzer Raumprüfung und Änderungsvorschlägen vor der Zuteilung
- Konfigurierbare harte und weiche Planungsbedingungen, darunter Tages- und Wochenregeln, Abstände, Verfügbarkeiten und Prüfungsblöcke
- Manuelle Anpassung des Plans per Drag-and-drop mit laufender Konfliktprüfung
- Prüfungsblöcke mit bis zu fünf gekoppelten Prüfungen
- Bearbeitung von Räumen, Zeiten, Lehrkräften und Bedingungen; Einstellungen werden gespeichert
- Undo und Redo für Änderungen in der Slotplanung
- Berücksichtigung von Nachteilsausgleichen (NTA) bei Vorbereitungszeiten
- Export als Word-Plan für Lehrkräfte, Schüler und Reinigungspersonal
- Excel-Export mit auswählbaren Spalten
- Statistik- und Belastungsreport für Lehrkräfte

## Voraussetzungen

KoPlaS benötigt Python und folgende Pakete:

- PySide6
- pandas
- OR-Tools
- python-docx
- openpyxl

Eine virtuelle Umgebung und die Installation der Pakete lassen sich beispielsweise so einrichten:

```bash
python -m venv .venv
```

macOS/Linux:

```bash
source .venv/bin/activate
```

Windows (PowerShell):

```powershell
.venv\Scripts\Activate.ps1
```

Anschließend die Abhängigkeiten installieren:

```bash
python -m pip install PySide6 pandas ortools python-docx openpyxl
```

## Module

| Datei | Aufgabe |
| --- | --- |
| `KoPlaS.py` (1.2.11 Build 88) | Grafische Desktop-Anwendung, Datenverwaltung, interaktive Planung und Exportsteuerung |
| `kolloPlaner.py` (0.2 Build 29) | Solver-Logik für die Zeit- und Raumplanung mit CP-SAT und MIP |
| `import_asv.py` (0.1 Build 6) | Einlesen und Umformen von ASV-CSV-Daten für den Import in den Planungsablauf |
| `export.py` (0.1 Build 14) | Erzeugung der Word-Pläne und Excel-Tabellen |
| `report.py` (0.3 Build 9) | Erstellung des Word-Statistik- und Belastungsreports |

## Hinweise

- Der Solver berücksichtigt harte Bedingungen zwingend und verwendet weiche Bedingungen zur Bewertung beziehungsweise Optimierung von Planvarianten.
- Die grafische Oberfläche unterstützt die Prüfung von Konflikten auch nach manuellen Änderungen.
- Für die Word- und Excel-Ausgaben müssen `python-docx` beziehungsweise `openpyxl` installiert sein.
- Der reguläre Planungsablauf erfolgt über die grafische Oberfläche. Die übrigen Python-Dateien stellen dafür Import-, Solver-, Export- und Reportfunktionen bereit.

## Version und Änderungshistorie

**Aktuelle Version 1.2.11 (Build 88) · Solver 0.2 (Build 29)**

### Version 1.2.11

- „Suchen“ filtert die Listen für Schüler, Prüfer, Beisitzer und Thema beim Tippen. Treffer erfüllen alle ausgewählten Kriterien exakt, auch „Kein Beisitzer“.
- Plan und Parkplatz zeigen den NTA-Prozentsatz unten rechts in der Prüfungskachel.
- „Prüfung bearbeiten“ im Kontextmenü von Plan und Parkplatz markiert die Prüfungszeile im Dialog. „Speichern“ übernimmt die Änderungen in den Plan, „Abbrechen“ verwirft sie. Undo und Redo gelten pro Feld.
- Die Statuszeile zeigt im Plan und im Parkplatz alle Regelverletzungen der fokussierten Prüfung.
- Vorschau und Plan prüfen dieselben Regeln. Beim Ziehen eines Blocks gilt die höchste Warnstufe (Rot vor Orange vor Gelb vor Blau).
- Unvollständige Kopplungen sind auch im Parkplatz rot. Vollständig geparkte Blöcke bleiben weiß. Violette Rahmen markieren Treffer.
- Die Livevorschau für Raster und Parkplatz endet auch bei Abbruch oder Ablage am Ausgangsort.
- Unter dem Solverprotokoll zeigt ein Balken die aktuelle Phase und den geschätzten Fortschritt aus Laufzeit und Lösungsqualität. 100 % erscheinen nach der Planübernahme.
- kleinere Anpassungen an der Text- und Informationsausgabe
- Die Solver-Endmeldung führt geringe Schülerabstände einmal auf. Startwünsche nennen Schülername und Fach.
- Die Raumdetails nennen die Gründe für fehlende Raumzuweisungen. Die Kommandozeile gibt die Parkplatzanzahl aus.

- „Analyse“ unter Einstellungen → Bedingungen prüft auch noch nicht übernommene Eingaben. Ein kleines Fenster zeigt den Fortschritt und fasst Engpässe und Änderungsvorschläge zusammen.
- Der Kurzlauf prüft die harten Bedingungen mit einem Zeitbudget von rund 60 Sekunden. Eine zulässige Zeitbelegung genügt für die Meldung „Plan besitzt keine unlösbaren Engstellen“.

### Version 1.2.10

- Änderungen der Zeitstruktur sind per Undo und Redo möglich. Belegte Slots können nicht entfernt werden.
- Planwechsel, CSV-Import und eine neue Zuteilung setzen Undo und Redo zurück.
- Unter „Weiche Regeln“ erlaubt bis zu N parallele Prüfungen pro Slot.
- Die Nachoptimierung prüft Fachblöcke in beide Richtungen und berücksichtigt die Tagesverteilung. Konsistente Slot 2 Präferenz
- Nach der Raumvergabe prüft der Solver ausgewählte Tagespaare auf Verbesserungen.
- Der Bedingungsdialog trennt harte und weiche Regeln optisch.
- Einzelne Prüfungen lassen sich wieder per Drag-and-drop aus dem Parkplatz in den Plan ziehen.
- „Min. Räume“ minimiert die täglich genutzte Raumzahl
- Beisitzeränderungen an einzelnen Prüfungen verwenden denselben Dialog und Undo-Schritt wie Sammeländerungen.
- Im Bedingungsdialog lassen sich Obergrenzen für Prüfungen pro Tag und für Prüfungstage in beiden Wochen je Lehrkraft festlegen. Pro Zeile steht ein Eintrag wie `AB: 3` oder `AB:3`. Der Wert darf unter dem Standard liegen. Beide Rollen zählen gemeinsam.
- Ein Blockbeginn in Slot 1 bleibt ohne gelbe Warnung, wenn Prüfer oder Beisitzer eine erhöhte Tagesgrenze hat und einhält. Der Solverbericht zeigt dieselben Startabweichungen wie die Liveprüfung.
- Prüfungen desselben Raum-Tagesblocks per Umschalt markieren und gemeinsam ändern/verschieben.

### Version 1.2.9

- Tageslimits zählen Prüfer- und Beisitzereinsätze gemeinsam; Import- und Startprüfungen wurden erweitert.
- Schülernamen passen sich im Plan und Parkplatz an die verfügbare Zellgröße an.
- Themenkopplungen werden in Solver und manueller Konfliktprüfung einheitlich bewertet.

### Version 1.2.8

- Import, Bearbeitung und Speicherung von Prüfungs-, Lehrkräfte- und Kursdaten verbessert.
- Word-Export, Lehrkräfteübersicht und Kursauswertung überarbeitet.
- Tab-Navigation und Undo/Redo im Ausschüsse- und Planungsdialog verbessert.

### Version 1.2.7

- Drei Word-Exportvarianten für Lehrkräfte, Schüler und Reinigungspersonal mit Auswahldialog
- Belastungswerte im Report werden nur für eingeplante Lehrkräfte berücksichtigt

### Version 1.2.6

- Suchfunktion für Schüler, Prüfer, Beisitzer und Themen
- Änderungen an Zeiten, Räumen und Bedingungen werden beim Schließen gespeichert

### Version 1.2.5

- Erweiterte Absperrungs- und Vorbereitungsplanung mit NTA-Berücksichtigung
- Belastungsparameter können angepasst und gespeichert werden
- Excel-Export enthält Themen; die auszugebenden Spalten sind auswählbar

### Version 1.2.4

- Fairere Verteilung der Prüfungsslots pro Schüler
- Lehrkräfte- und Kursdaten können angepasst und gespeichert werden
- Dialoggrößen und Blockdarstellung wurden für unterschiedliche Betriebssysteme angepasst

### Version 1.2.3

- Prüfungskopplungen mit bis zu fünf Prüfungen
- Konfliktmarkierungen beim Öffnen einer Datei und Prüfungszahlen pro Tag
- Räume können über ein Kontextmenü geändert, ergänzt und entfernt werden

### Version 1.2.2

- Statistikreport um Lehrkräftedaten erweitert
- Dateistatus und Protokollmeldungen verbessert
- Speichern unter sowie eine Summenzeile im Lehrkräfte-Dialog ergänzt
- Prüfungen im Parkplatz werden ohne ungültige Slotdaten geführt

### Version 1.2

- Deutsche PySide6-Übersetzungen und native Dialoge

### Version 1.1

- Import von Lehrkräften mit UPZ sowie Oberstufenkursen mit WS-, S- und K-Daten
- Schulname und Vorbereitungsraum in den Plan übernommen
- Prüfungsbelastung und Raum-/Zeitsortierung ergänzt
- Speichern bei Änderungen sowie weitere Einstellungen für Lehrkräfte ergänzt

### Version 1.0

- Grafische Oberfläche mit manueller Prüfungsverschiebung
- Parkplatz für nicht zugewiesene Prüfungen
- Prüfung von Bedingungen bei manuellen Änderungen sowie Undo und Redo für die Slotplanung
- Word-Export

### Version 0.1

- Erste CP-SAT-Planung mit verschiebbaren Prüfungen und Word-Export
