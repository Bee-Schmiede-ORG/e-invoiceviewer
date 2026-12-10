# Freigabecheck: BEE-SCHMIEDE E-Rechnung

**Kandidat 1.2.0; noch keine öffentliche Freigabe.**

## Vorliegende Nachweise

- Der Kandidat basiert auf [PR #57](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/pull/57).
  Für 1.1.5 belegt die [Windows-CI](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/actions/runs/48565483157)
  den x86/x64-Build, die einzelnen Worker-/Paketprüfungen und den Defender-Scan
  von Setup und entpackten Dateien ohne Fund. Echtzeitschutz des gehosteten
  Scanners war nicht aktiv. Das ist keine Abnahme am Ziel-Windows.
- Der Betreiber hat die Funktion in Outlook und eine eigene Netzwerkprüfung
  positiv zurückgemeldet und die Veröffentlichung beauftragt. Die ursprüngliche
  Testmeldung zeigte die Anzeige der ersten Datei, fehlendes lokales Java und
  eine Warnung zum Einlesen eines Anhangs. Die spätere positive Rückmeldung
  ist ein Betreibernachweis, kein protokollierter Einzeltest oder Netzwerk-Trace.
- Die fünf deutschen ZUGFeRD-/Factur-X-Profile nutzen getrennte lokale
  PDF/A-/Hybridcontainer- und XSD-/Schematron-Prüfungen. Kein grünes Ergebnis
  ohne sämtliche Schritte. MINIMUM und BASIC WL sind keine EN-16931-Vollprofile.
  Mustang 2.26.0 und automatische Anhangsverarbeitung bleiben deaktiviert.

## Vor öffentlicher Freigabe

1. Windows-CI, Defender und SHA-256 des **exakten** 1.2.0-Setups dokumentieren;
   CI- und Ziel-Windows-Nachweis nicht gleichsetzen.
2. Offene Sicherheits- und Funktionsnachweise gemäß
   [Windows-Checkliste](OUTLOOK-TESTCHECKLISTE.md) und
   [Sicherheitsreview](../SECURITY-REVIEW.md) prüfen. Die Job Object-Grenzen
   begrenzen Zeit, Speicher und Kindprozesse, sind aber keine Netzsandbox.
   Ungeklärte kritische Befunde blockieren die Freigabe.
3. Das Setup installiert den Viewer, noch **keine** Java-Laufzeit oder
   Regelpakete. Anzeigen, Drucken und Speichern benötigen kein Java.
   Für die vollständige formale Prüfung gelten die lokalen Voraussetzungen der
   [Anleitung](../outlook/classic/VALIDIERUNG-DE.md). Das FeRD-Originalpaket
   nicht ohne verifizierte Weiterverteilungsrechte beilegen.
4. Erst danach aus dem gemergten Stand den stabilen Tag `viewer-v1.2.0`
   veröffentlichen und Setup, SHA-256 und deutsche Hinweise ohne GitHub-Konto
   anbieten. Die fehlende Herausgebersignatur offen benennen; keine
   Schutzwarnungen umgehen. Nach Veröffentlichung den öffentlichen Download
   und die Updateerkennung aus der älteren Viewer-Version prüfen.

Nicht in 1.2.0: #38 automatische Eingangsprüfung, #43 Lesebereich,
#51 gemeinsamer Export und Archivierung.
