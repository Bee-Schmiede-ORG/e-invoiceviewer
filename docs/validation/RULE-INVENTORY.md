# E-Rechnungsregeln: Inventar und Prüfnachweise (#44)

Stand 10.12.2026. Nur amtliche bzw. von den Standardherausgebern veröffentlichte
Quellen. Kein SmartTools-Material. Dieses Inventar ist keine Rechts-, Zahlungs-
oder Echtheitsprüfung und ändert kein Regelwerk zur Laufzeit.

| Regelbestand | Version | Vorkommen | verschiedene IDs | Produktstatus |
|---|---|---:|---:|---|
| EN 16931 UBL | im KoSIT-Bundle 1.3.16 | 979 | 979 | aktiv bei passenden lokalen KoSIT-Szenarien |
| EN 16931 CII | im KoSIT-Bundle 1.3.16 | 806 | 806 | aktiv bei passenden lokalen KoSIT-Szenarien |
| XRechnung UBL | 3.0.2 / Paket 2026-08-31 | 77 | 77 | zusätzlich aktiv im passenden KoSIT-Szenario |
| XRechnung CII | 3.0.2 / Paket 2026-08-31 | 74 | 74 | zusätzlich aktiv im passenden KoSIT-Szenario |
| EN 16931 UBL / CII | offizieller Vergleich 1.3.17 | 982 / 810 | 982 / 810 | nicht im aktuellen KoSIT-Bundle |
| Factur-X EXTENDED | 1.09.2, FeRD-Referenzarchiv | 1464 | 943 | Referenz, keine aktive Hybridvalidierung |
| Factur-X EN16931 | 1.09.2, FeRD-Referenzarchiv | 627 | 433 | Referenz, keine aktive Hybridvalidierung |
| Factur-X BASIC WL | 1.09.2, FeRD-Referenzarchiv | 337 | 278 | Referenz, keine aktive Hybridvalidierung |
| Factur-X BASIC | 1.09.2, FeRD-Referenzarchiv | 472 | 385 | Referenz, keine aktive Hybridvalidierung |
| Factur-X MINIMUM | 1.09.2, FeRD-Referenzarchiv | 66 | 55 | Referenz, keine aktive Hybridvalidierung |

Bei FeRD ist [2.6 / Factur-X 1.10](https://www.ferd-net.de/publikationen-produkte/publikationen/detailseite/zugferd-26-deutsch)
veröffentlicht und ab 04.01.2027 gültig. Nicht mit dem am Stichtag gültigen
[2.5.2 / 1.09.2](https://www.ferd-net.de/publikationen-produkte/publikationen/detailseite/zugferd-252-deutsch)
oder französischen CTC-Zusatzregeln verwechseln. Die FeRD-Seite verlangt
Name, E-Mail und ausdrückliche Zustimmung beim Download. Keine Daten übermitteln,
keinen Zugriff vortäuschen und keine vermuteten Zahlen als offizielle Bestätigung
ausgeben. Ein zulässig lokal bezogener ZIP kann später über den SHA-256-geprüften
Import verwendet werden. Die [Nutzungsbedingungen](https://www.ferd-net.de/ueber-uns/ressourcen-1/veroeffentlichungen/haftungsausschluss-und-nutzungsrechte)
nennen Apache-2.0 für technische Schemata/Schematron, nicht für beliebige
Spezifikationstexte.

## Verifiziertes FeRD-Referenzarchiv für alle fünf Profile

Das deutschsprachige Paket von der [offiziellen FeRD-Produktseite](https://www.ferd-net.de/publikationen-produkte/publikationen/detailseite/zugferd-252-deutsch) wurde lokal bezogen und mit SHA-256 `4d35c28b486de495b9db58581b1e5b5e38eeaf83b409e813bd8fe1ace7f7d72e` inventarisiert. Es wird nicht ins Repository übernommen. Die [CSV-Zusammenfassung](ferd-2.5.2-coverage.csv) dokumentiert Archivpfade, SHA-256 der fünf Schematron-Dateien und Zählweise. Die drei bereits aus FNFE v1.4.0.03 verfügbaren Basis-Schemas für BASIC WL, EN16931 und EXTENDED sind bytegleich mit den entsprechenden FeRD-Dateien.

Alle fünf FeRD-Dateien zusammen enthalten **1.852 benannte Schematron-Assertions** sowie **872 unbenannte Schematron-Reports**, also **2.724 statische Katalogzeilen**. Mit den zwei CEN-1.3.17-Spalten und den zwei zusätzlichen XRechnung-Spalten ergibt der offizielle Vergleich **4.037 benannte Assertions / 2.635 unterschiedliche IDs über alle neun Spalten**, zuzüglich 872 unbenannter Reports. Kein Dokument löst alle Ausdrücke aus; diese Zählung sagt nichts über PDF/A-, XSD- oder produktive Profilabdeckung. Die historischen aktiven CEN-1.3.16-Referenzzeilen sind bei diesem Vergleich ausgeschlossen.

Lokal mit dem unveränderten Generator ausgeführt: Der vollständige Lauf erzeugte **6.694 Datensätze im Katalog** einschließlich des Versionsvergleichs, 11 Abdeckungszeilen und 11 Szenarien. Zum Reproduzieren:

```bash
python tools/validation/rule_inventory.py \
  --kosit /path/to/kosit.zip --cen-ubl /path/to/ubl.zip --cen-cii /path/to/cii.zip \
  --ferd /path/to/ferd-2.5.2-de.zip \
  --ferd-sha256 4d35c28b486de495b9db58581b1e5b5e38eeaf83b409e813bd8fe1ace7f7d72e \
  --out validation-evidence
```

Der automatisierte öffentliche CI-Lauf bleibt beim frei abrufbaren FNFE-Teilbestand. Er soll kein Bezugsformular absenden. Die FeRD-Zählung ist ein lokaler statischer Nachweis; für Laufzeitbefunde gelten die gesondert dokumentierten Integrationsprüfungen.

## Wiederholen und prüfen

CI-Artefakt `official-validation-evidence`: `catalog.csv` (eine Zeile pro
Vorkommen, mit Kontext und Test), `coverage.csv` (je Version und Syntax die
Anzahl der Vorkommen und verschiedener IDs getrennt), `scenarios.csv` (passende
Profilkennung und konfigurierte XSD-/XSL-Ressourcen), `cen-version-gap.csv`
(IDs und Vorkommen pro CEN-Version, ohne Gleichwertigkeitsbehauptung) und
`regressions.csv`.
`python tools/validation/rule_inventory.py --help` beschreibt die Dateieingaben;
`--fnfe` nutzt das öffentliche Archiv mit drei Basisprofilen, alternativ nimmt
`--ferd` mit `--ferd-sha256` ein überprüftes lokales Archiv der Version 1.09.2.
Versions- und Profilabdeckung sowie XSD/Schema und PDF/A sind keine austauschbaren
Kennzahlen: gezählt werden statische Schematron-Assertions, nicht XML-Felder,
XSD-Constraints, PDF/A-Checks oder pro Rechnung ausgeführte Validierungsregeln.
Die Referenz 4037 ist keine Sollzahl. Gleiche IDs oder Zahlen belegen keine
übereinstimmenden Ausdrücke oder Schweregrade.

Quellen und Zuordnung der CSV-Teile:

- [KoSIT-Regelpaket 2026-08-31](https://github.com/itplr-kosit/validator-configuration-xrechnung/releases/tag/v2026-08-31),
  [Lizenz des Pakets](https://github.com/itplr-kosit/validator-configuration-xrechnung/blob/v2026-08-31/LICENSE).
  KoSIT 1.6.3 ist Apache-2.0. Die in KoSIT enthaltenen CEN-Regelartefakte
  stammen aus dem EUPL-1.2-EN16931-Projekt, die Szenarien aus der KoSIT-Konfiguration.
- [CEN EN 16931 1.3.17](https://github.com/ConnectingEurope/eInvoicing-EN16931/releases/tag/validation-1.3.17),
  [EUPL-1.2 Lizenz](https://github.com/ConnectingEurope/eInvoicing-EN16931/blob/validation-1.3.17/LICENSE.txt).
  Die Zeilen für 1.3.17 stammen aus den offiziellen präprozessierten
  Schematron-Dateien und sind separate Referenzen, kein ungeprüftes Upgrade.
- [FNFE v1.4.0.03](https://github.com/fnfempe/France_RFE/releases/tag/v1.4.0.03),
  [Apache-2.0 Lizenz](https://github.com/fnfempe/France_RFE/blob/a63e6b538bdaff460f17c38dc1bc5455cf1ba35a/LICENSE).
  Nur die expliziten FACTUR-X-Basis-Schematrons dieses Archivs; keine FR-CTC-
  bzw. BR-FR-Overlays. Für alle Quellen werden Version, Pfad, Regel-ID,
  Originalschwere (soweit vorhanden) und Kontext nicht umgedeutet.

## Reale KoSIT-CLI-Regression mit synthetischen Rechnungen

Originale öffentliche [KoSIT-Testfälle](https://github.com/itplr-kosit/xrechnung-testsuite)
UBL/CII sowie einzelne Mutationen, lokal mit den in der CI gepinnten Dateien:

| Fall | Offizielles KoSIT-Gesamturteil | beobachteter Befund |
|---|---|---|
| Gültiges UBL / CII | akzeptiert / akzeptiert | BR-DE-TMP-32 (Information) |
| Fehlende Käuferreferenz | abgelehnt | BR-DE-15 (Fehler) |
| Ungültige IBAN-Prüfsumme | **akzeptiert** | BR-DE-19 (**Warnung**) |
| Falscher fälliger Betrag | abgelehnt | BR-CO-16 (Fehler) |
| Falscher Steuerbetrag | abgelehnt | BR-CO-17 und weitere Fehler |
| Drei Nachkommastellen beim fälligen Betrag | abgelehnt | BR-DEC-18 und weitere Fehler |
| Ungültige Rechnungswährung | abgelehnt | BR-CL-04 und weitere Fehler |

Akzeptiert heißt daher nicht „keine Warnungen“ oder „Konto verifiziert“.
Die Prüfungen belegen diese Fälle und ihre IDs; sie beweisen keine Ausführung
aller katalogisierten Bedingungen oder vollständige Abnahme aller Profile.
Auch echte Windows-/Outlook-Abnahme und Hybrid-/PDF/A-Regelpfad bleiben getrennt.
