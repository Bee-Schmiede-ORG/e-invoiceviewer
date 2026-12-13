# FeRD 2.5.2: Fünf offizielle PDF/XML-Paare lokal geprüft

> Historischer Forschungsstand. Der veröffentlichte Installer 1.5.0 enthält tatsächlich das vollständige 2.5.2-ZIP. Die Übernahme technischer Regeln und die Weitergabe des kompletten Infopakets sind getrennt zu beurteilen; siehe [Abhängigkeiten](VIEWER-150-DEPENDENCIES.md).

Stand 10.12.2026. **Entwicklungsnachweis, keine Freigabe und kein Verarbeitungspfad
für eingehende PDFs.** Der Viewer meldet weiter „Nicht geprüft“, wo keine
freigegebene formale Hybridprüfung ausgeführt wird.

## Herkunft und Verfahren

- [Offizielles FeRD-Infopaket 2.5.2, deutsche Fassung](https://www.ferd-net.de/publikationen-produkte/publikationen/detailseite/zugferd-252-deutsch):
  bezogene ZIP-Datei SHA-256 `4d35c28b486de495b9db58581b1e5b5e38eeaf83b409e813bd8fe1ace7f7d72e`.
  [Nutzungsrechte](https://www.ferd-net.de/ueber-uns/ressourcen-1/veroeffentlichungen/haftungsausschluss-und-nutzungsrechte)
  beachten; das ZIP, Schema-/Regeldateien und Musterbelege werden **nicht**
  im Repository oder im Installer weiterverteilt.
- Ein PDF/XML-Paar je Profil aus dem offiziellen ZIP. Pro Profil geprüft:
  deklarierte PDF/A-3-Stufe mit signiertem veraPDF 1.30.4, genau eine benannte
  XML-Rechnungsanlage, Abgleich mit der begleitenden Hersteller-XML nach
  Kanonisierung, XML-Profilschlüssel, die vier offiziellen XSD-Dateien und
  die originale kompilierte Schematron-Prüfung mit CodeDB. Kein SmartTools,
  kein Mustang, keine echten Rechnungen, keine Netzoperation im Testskript.
- Separat stichprobenartig XMP geprüft: PDF/A-Part/Level, bei zwei Mustern
  die fünf Factur-X-Werte; bei den anderen fehlte bereits der
  Factur-X-`ConformanceLevel` im erwarteten Namensraum. Das ist keine
  Gesamtprüfung der Hybrid-Metadaten oder der Anhangsbeziehung.

| Profil / Beispieldatei | veraPDF | XML-Anlage und Profil | XSD / Schematron | Factur-X-XMP-Stichprobe |
|---|---|---|---|---|
| MINIMUM, `MINIMUM_Rechnung_fx.pdf` | 3b bestanden | kanonisiert übereinstimmend | bestanden, keine fehlgeschlagenen Assertions | geprüfte Felder passend |
| BASIC WL, `BASIC-WL_Einfach_fx.pdf` | 3b bestanden | kanonisiert übereinstimmend | bestanden, keine fehlgeschlagenen Assertions | geprüfte Felder passend |
| BASIC, `B01_01_Einfach_fx.pdf` | 3u bestanden | kanonisiert übereinstimmend | bestanden, keine fehlgeschlagenen Assertions | kein Factur-X-`ConformanceLevel` |
| EN 16931, `E05_01_Einfach_fx.pdf` | 3u bestanden | kanonisiert übereinstimmend | bestanden, keine fehlgeschlagenen Assertions | kein Factur-X-`ConformanceLevel` |
| EXTENDED, `X19_01_Warenrechnung_fx.pdf` | 3u bestanden | kanonisiert übereinstimmend | bestanden, keine fehlgeschlagenen Assertions | kein Factur-X-`ConformanceLevel` |

Negativkontrolle: ausschließlich die abgetrennte EN-16931-Muster-XML wurde
beim Zahlbetrag verändert. XSD akzeptierte den Dezimalwert, das unveränderte
offizielle Schematron meldete `BR-CO-16`. Das PDF blieb unverändert. Die zwei
MINIMUM-/BASIC-WL-Formatprüfungen sind **keine** Aussage zur Anerkennung als
E-Rechnung im deutschen Umsatzsteuerrecht.

## Reproduzieren

Linux, vertrauenswürdig installiertes Java 21 und Poppler. Die geprüften
JAR-Herkünfte und Prüfsummen stehen im [Referenznachweis](VALIDIERUNG-HYBRID-NACHWEIS.md).
Das Skript akzeptiert nur den oben genannten ZIP-Hash sowie die gepinnten
JAR-Dateien; keine anderen Rechnungsdateien als Eingabe.

```sh
python3 outlook/classic/scripts/probe_ferd_reference.py \
  --java /usr/bin/java --pdfdetach /usr/bin/pdfdetach --pdfinfo /usr/bin/pdfinfo \
  --vera-jar ./bin/cli-1.30.4.jar --kosit-jar ./validator-1.6.3-standalone.jar \
  --ferd-zip ./ZUGFeRD-2.5.2-DE.zip
```

Offen bleiben insbesondere vollständig regelgebundene Hybridmetadaten und
deren Fehlerklassifizierung, mehr Positiv-/Negativfälle sowie harte
Netz-/Prozessisolation und Nachweis auf Windows/Outlook. Aus PDF/A und
XML-Geschäftsregeln folgt weder eine vollständige Hybridkonformität noch
Übereinstimmung des sichtbaren PDF-Inhalts mit der strukturierten Rechnung.
