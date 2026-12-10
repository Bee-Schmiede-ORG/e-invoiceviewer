# Freigabecheck: BEE-SCHMIEDE E-Rechnung

**Entscheidung: keine öffentliche Freigabe.** 1.1.4 ist ein Testkandidat,
kein Release-Tag. Der Betreiber hat einen positiven praktischen Test
vorheriger Funktionen gemeldet. Dabei wurden keine einzelnen
Sicherheits-, Bitness- oder Netztests protokolliert. Das ersetzt keine
Freigabe des neuen, exakt identifizierten Installers.

## Nächste Schritte

1. **Hybridprüfung vervollständigen (#24/#44).** Das offizielle
   [FeRD-Infopaket ZUGFeRD 2.5.2 / Factur-X 1.09.2 (Deutsch)](https://www.ferd-net.de/publikationen-produkte/publikationen/detailseite/zugferd-252-deutsch)
   einschließlich XSD, Schematron, Codelisten und Beispielen für MINIMUM und
   BASIC beziehen. Kein Formular mit fremden oder erfundenen Daten absenden.
   Mit [vorliegenden Nachweisen](VALIDIERUNG-HYBRID-NACHWEIS.md) für BASIC WL,
   EN16931 und EXTENDED kombinieren. PDF/A-, XML- und Hybrid-Metadaten/
   Anhangsprüfung vollständig in einen nachweislich lokalen Prüfpfad bringen;
   ohne vollständige Prüfung kein grüner Status. Mustang 2.26.0 bleibt aus.
   Eine Prüfung eines eingeschränkten Profils ersetzt keine Bewertung seiner
   steuerlichen Eignung. ZUGFeRD/Factur-X ist im Kandidaten bereits sichtbar,
   wird im Produkt jedoch noch nicht formal validiert.
2. **Sicherheit auf echtem Windows (#34/#9).** Ausschließlich mit synthetischen
   Belegen, Testprofil, aktiven Schutzmaßnahmen und nachweislich identischem
   Installer prüfen. Windows-, Outlook-, WebView2- und Java-Version sowie
   Bitness, Commit und SHA-256 notieren. Gemäß W30 zunächst den Leerlauf von
   Windows/Office aufzeichnen, anschließend manuelle Anzeige/Prüfung und
   bewusste Updateprüfung getrennt. Prozesse und Zweige für DNS/TCP/UDP
   erfassen, Ziele zuordnen; bei nicht zuordenbarem Verkehr keine Freigabe.
   W31: Defender mit aktivem Echtzeitschutz am konkreten Setup und den
   entpackten Dateien. W41: Bei Eingang, Öffnen und Auswahl darf kein
   Anhangsprozess starten.
3. **Praktische Windows-Abnahme.** [Outlook-Testcheckliste](OUTLOOK-TESTCHECKLISTE.md)
   einschließlich Status bei Auswahlwechsel/mehreren Anlagen, lokalem Export,
   vorhandenem manuellen Prüfvermerk und tatsächlichem Upgrade/Rückfall in
   Outlook abarbeiten. Bei unterstütztem x86/x64 die Testmatrix ausweisen.
   Die automatische Eingangsprüfung #38, Lesebereich #43 und der
   gemeinsame Export #51 sind ausdrücklich nicht Teil von V1.
4. **Repository und Veröffentlichung erst danach.** Der integrierte
   Entwicklungsstand liegt gestapelt auf den Viewer-PRs (bis #32, #42, #50);
   die Roadmap liegt separat in #16. Nach unabhängiger Prüfung die
   zusammengehörigen Änderungen kontrolliert in den Standardbranch main
   überführen, ohne Änderungen an Archiv, Thunderbird oder Android.
   Erst nach Freigabe den stabilen Tag viewer-v1.2.0, die öffentliche
   Setup-Datei BEE-SCHMIEDE-E-Rechnung-1.2.0-Setup.exe, SHA-256 und deutsche
   Installations-/Release-Hinweise bereitstellen. Herausgebersignatur prüfen;
   eine fehlende Signatur offen nennen, keine Sicherheitswarnung umgehen.
   Bei öffentlichem Release die Updatefunktion anschließend bewusst gegen
   den veröffentlichten Tag aus einer älteren geprüften Fassung prüfen.

## Einordnung vorhandener Nachweise

- Die reguläre Windows-CI testet kompilierte x86/x64-Komponenten,
  Aufbau und Hash des Einzelinstallers sowie den Defender-Scan.
  Das ist kein praktischer Test in Outlook oder Nachweis des Netzverkehrs.
- Bisherige technische Mitigierungen bleiben wirksam: PDF-Arbeit in
  ressourcenbegrenzten Windows-Kindprozessen, gepinntes lokales KoSIT-Paket,
  keine Aktivierung von Mustang und keine automatische Anhangsverarbeitung.
  Das Job Object ist keine Netzwerk- oder Rechte-Sandbox.
- Der wöchentliche Prüfworkflow für Regelwerksversionen wird erst im
  Standardbranch aktiv. Weder er noch der Viewer installiert automatisch
  Regeln oder Programmupdates.
