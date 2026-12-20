# Lokale Offline-Validierung

Die Rechnungsanzeige benötigt weder Java noch Validatoren. **„Rechnung prüfen“** führt die formale Regelprüfung ausschließlich auf ausdrückliche Nutzeraktion in separaten, begrenzten Java-Hilfsprozessen aus dem Viewer aus – niemals automatisch beim Maileingang oder Öffnen einer E-Mail. Die Originalrechnung bleibt unverändert; es gibt keinen Upload und keinen lokalen Server.

---

## Gebündelte Offline-Prüfumgebung (seit Version 1.3.0)

Der Offline-Einzelinstaller **`viewer-<Version>-setup.exe`** liefert eine **private Java-21-Laufzeit** (per `jlink` aus Eclipse Temurin erzeugt, ohne Änderungen an `JAVA_HOME` oder `PATH`) sowie alle geprüften Validatoren und Regelpakete direkt unter `%LOCALAPPDATA%\BeeSchmiede\EInvoiceViewer\Validation-<Version>` mit:

- **KoSIT Validator 1.6.3** (`validator-1.6.3-standalone.jar`, Apache-2.0, enthält Saxon-HE 12.9 unter MPL-2.0) und das komplette **[XRechnung-Regelwerk 2026-08-31](https://github.com/itplr-kosit/validator-configuration-xrechnung/releases/tag/v2026-08-31)** (XRechnung 3.0.2 / EN 16931; ZIP-SHA-256: `2530cd107c414511c5d0462ec10f886910395abfca820db82e83d70bf01221a8`).
- **veraPDF 1.30.4** (`cli-1.30.4.jar`, MPL-2.0; SHA-256: `61f833f6766ca277784fe70b2048161b2ca65ee0de2f3ba092b822ba883c63ac`) für die PDF/A- und Hybrid-Container-Prüfung.
- **FeRD ZUGFeRD 2.5.2 / Factur-X 1.09.2** (`Validation\Factur-X\ZUGFeRD-2.5.2-rules.zip`, SHA-256: `6c5497c93c4f5f9c137644ca132544b849a1aff3fe23020408ef7365c88cfb46`) für alle fünf offiziellen Profile. Ab Belegvisier 1.5.1 enthält das Paket nur die 30 Laufzeitdateien sowie Lizenz- und Herkunftshinweise. [Lizenzbewertung](../../docs/FERD-71-PAKETLIZENZ.md).

Ab 1.5.0 verwendet die Laufzeit einen versionsspezifischen Ordner `%LOCALAPPDATA%\BeeSchmiede\EInvoiceViewer\Validation-<Version>` (z. B. `Validation-1.5.2`). Die Werkzeuge des Vorgängers werden nicht überschrieben; ein Rückfall kann weiterhin seinen eigenen Regelstand verwenden.

**Herkunft:** Belegvisier ist eine Anwendung der EN-16931-Veröffentlichung. Die Wiedergabe der technischen Inhalte erfolgt mit Erlaubnis von CEN und DIN als Inhabern der Urheberrechte an der Norm nach den veröffentlichten FeRD-Bedingungen. Dies bedeutet keine Produktbilligung. Lizenztext und Hinweise befinden sich im Regelpaket und in THIRD_PARTY_NOTICES.md.

### Integritätsprüfung vor jedem Lauf
- Der Viewer lädt zur Laufzeit **keine** Prüfpakete herunter und nutzt kein fremdes `JAVA_HOME`.
- Vor der Ausführung prüft der Viewer die SHA-256-Prüfsummen der JARs, des FeRD-Archivs sowie aller 97 Dateien der entpackten XRechnung-Konfiguration gegen fest hinterlegte Originalwerte. Fehlende, veränderte oder zusätzliche Einträge sowie symbolische Links und Windows-Verzeichnisverknüpfungen werden abgelehnt.
- Nur die geprüften Bytes werden in einen temporären Arbeitsordner kopiert. Windows-Jobgrenzen begrenzen Zeit, Speicher und Kindprozesse (keine Betriebssystem-Netzsandbox).

---

## ZUGFeRD / Factur-X (manuelle Hybridprüfung)

Unterstützte Prüfprofile von **ZUGFeRD 2.5.2 / Factur-X 1.09.2**: **MINIMUM**, **BASIC WL**, **BASIC**, **EN16931**, **EXTENDED** sowie **XRECHNUNG** (die eingebettete `xrechnung.xml` wird nach bestandener `veraPDF`-Containerprüfung direkt mit KoSIT geprüft).

- Ein Befund **„Bestanden“ / „Gültig“** setzt ein erkanntes Profil, genau die zugeordnete XML-Datei im Container, bestandene PDF/A-Prüfung durch veraPDF sowie bestandene XSD- und Schematron-Regeln voraus.
- Bei **MINIMUM** und **BASIC WL** wird ausdrücklich nur das jeweilige eingeschränkte Profil ausgewiesen, kein EN-16931-Vollprofil.
- Nicht unterstützte Beziehungen, fehlende/beschädigte Werkzeuge, Zeitüberschreitungen oder widersprüchliche Metadaten erhalten **kein** grünes Gesamturteil, sondern werden klar als *„Fehlgeschlagen“* oder *„Nicht geprüft / technisch unvollständig“* getrennt ausgewiesen.
- Schematron-Originalmeldungen (`svrl:text`) und XML-Pfade (`@location`) werden vom FeRD-XML-Worker begrenzt und bereinigt an den Prüfbericht durchgereicht.
- Der Viewer prüft **keine visuelle Gleichheit** zwischen PDF-Darstellung und XML-Daten. **Mustangproject (inkl. 2.27.0, #73) bleibt im Viewer dauerhaft deaktiviert.**
- Hintergrund und Referenzläufe: [VALIDIERUNG-HYBRID-NACHWEIS.md](../../docs/VALIDIERUNG-HYBRID-NACHWEIS.md) und [VALIDIERUNG-HYBRID-FERD-252.md](../../docs/VALIDIERUNG-HYBRID-FERD-252.md).

---

## Prüfbericht, Übersicht und Exporte (Version 1.4.0)

Der Prüfbericht trennt eindeutig zwischen **Bestanden**, **Warnungen**, **Fehlgeschlagen**, **Nicht geprüft / technisch unvollständig** und **Nicht zutreffend** je Prüfbereich (XML/XSD, EN 16931, XRechnung-/ZUGFeRD-Regeln, PDF/A, Hybridcontainer) ohne Doppelzählung.

- **Basisinformationen & Nachvollziehbarkeit:** Enthält u. a. die **SHA-256-Prüfsumme der Originalrechnung**, Dateiname, Prüfzeitpunkt, verwendete Werkzeug-/Regelversionen sowie den Hinweis zum PDF/XML-Abgleich und PDF-Exportformat.
- **Detailbefunde mit Filter:** Filterbar nach *Alle*, *Fehler*, *Warnungen* und *Hinweise*. Regelhinweise stammen unverändert vom Validator (teils auf Englisch); verständliche deutsche Ergänzungen werden nur für eindeutig zugeordnete Regeln ergänzt (z. B. [BR-CO-16](https://docs.peppol.eu/poacc/billing/3.0/rules/ubl-tc434/BR-CO-16/) oder [BR-CO-17](https://docs.peppol.eu/poacc/billing/3.0/rules/ubl-tc434/BR-CO-17/)), ohne das amtliche Urteil zu verändern.
- **Exportoptionen (ausschließlich auf Klick, ohne stilles Überschreiben):**
  - **Als PDF speichern …:** Direkter Export als Standard-PDF (ehrlich ausgewiesen – derzeit kein PDF/A-2b).
  - **Rechnung & Prüfbericht speichern …:** Legt das bytegetreue Rechnungsoriginal und den zugehörigen PDF-Prüfbericht gemeinsam in einem gewählten lokalen Ordner ab.
  - **Validator-XML speichern …:** Exportiert die unveränderten maschinenlesbaren Originalberichte der eingesetzten Validatoren (z. B. KoSIT-XML, veraPDF-XML).
  - **Befunde als CSV …:** UTF-8 mit Semikolon und Formelschutz gegen Tabellenkalkulations-Formeln.
  - **Prüfbericht speichern … (TXT)** und **Als PDF drucken …** (über Microsoft Print to PDF).

### Wichtige Hinweise
- Beispiel aus der synthetischen KoSIT-Prüfung: Eine fehlerhafte IBAN-Prüfsumme meldet das gepinnte XRechnung-Profil unter `BR-DE-19` als **Warnung**. Das Rechenergebnis der IBAN bestätigt weder Konto noch Kontoinhaber; der Viewer wertet eine amtliche Warnung nicht eigenständig als Ablehnung.
- Eine formale E-Rechnungsvalidierung ersetzt **weder einen Virenscan** noch eine **fachliche, steuerliche oder rechtliche Prüfung** und stellt **kein GoBD-Archiv** dar.
- Berichte können vertrauliche Rechnungsdaten enthalten – nur bewusst weitergeben.
