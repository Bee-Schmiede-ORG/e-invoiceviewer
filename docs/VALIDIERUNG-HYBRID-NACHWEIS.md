# Lokale ZUGFeRD-/Factur-X-Prüfung: PDF/A-Referenz und Freigabegrenzen (#24)

Stand 10.12.2026. **Dieser Nachweis betrifft PDF/A-3b, nicht die formale
Gesamtkonformität einer Rechnung.** Der Viewer ändert seine Entscheidung nicht:
Hybrid-PDFs werden angezeigt, aber die Validierung bleibt „Nicht geprüft“.
Mustang 2.26.0 wird nicht gestartet oder installiert. Kein Produktiv-Rollout.

## Geprüfter PDF/A-Baustein

- [veraPDF 1.30.4 / Release-Hinweise](https://github.com/veraPDF/veraPDF-library/releases/tag/v1.30.4)
  über die [offizielle Download-Anleitung](https://docs.verapdf.org/install/).
  Das ZIP wurde vor der temporären CLI-Installation mit der offiziellen
  GPG-Signatur und dem vollständigen Fingerprint
  `13DD102B4DD69354D12DE5A83184863278B17FE7` verifiziert.
- SHA-256 ZIP:
  `04415ef3f149526a3048b9889723e81320ddf013bd891bcc7f0f297f3eadcc23`.
  SHA-256 entpacktes `bin/cli-1.30.4.jar`:
  `61f833f6766ca277784fe70b2048161b2ca65ee0de2f3ba092b822ba883c63ac`.
  Die CLI meldet GPLv3 und MPLv2-or-later; in diesem PR wird **kein** Drittprodukt verteilt.
- [Korpus, exakter Commit](https://github.com/veraPDF/veraPDF-corpus/tree/bb75f4f0073d9350dfd058c0162a367e6fadf25e/PDF_A-3b/6.8%20Embedded%20files)
  (CC BY 4.0, kein Belegdatenbestand). Die zwei Testdateien wurden unverändert
  nur temporär bezogen. Der Akzeptanztest akzeptiert ausschließlich die
  bekannten Prüfsummen und das geprüfte JAR, keine eingehenden Rechnungen.
- Java 21/Linux: Der Positivfall `6-8-t02-pass-a.pdf` war konform (Exit 0).
  Der Negativfall `6-8-t02-fail-a.pdf` war nicht konform (Exit 1):
  ISO 19005-3:2012, Klausel 6.8, Test 4. Der Probe-Parser fordert genau ein
  vollständiges XML-Ergebnis der erwarteten Version, stimmt Prozess- und
  Berichtsstatus ab und erlaubt keine DTD. Eine Normverletzung ist nicht mit
  einem Parser-/Ablauffehler gleichzusetzen.

Reproduzieren (in einer Testumgebung, Teile vorher aus diesen Quellen beziehen):

```sh
python3 outlook/classic/scripts/probe_verapdf.py \
  --java /usr/bin/java --jar ./bin/cli-1.30.4.jar \
  --pass-fixture './veraPDF test suite 6-8-t02-pass-a.pdf' \
  --fail-fixture './veraPDF test suite 6-8-t02-fail-a.pdf'
```

Der Probeprozess hat ein Zeitlimit, einen JVM-Heapdeckel und je ein Größenlimit
für die Ausgabe und Ausgabedateien. Das ist **kein** Windows-Sicherheits- oder
Netzisolationstest und behandelt nur PDF/A-3b. Ein echtes Hybriddokument kann
weitere Vorgaben und ggf. ein anderes PDF/A-3-Konformitätslevel haben.

## Profil-Artefakte und Restumfang

[FeRD 2.5.2](https://www.ferd-net.de/publikationen-produkte/publikationen/detailseite/zugferd-252-deutsch)
dokumentiert je eines für MINIMUM, BASIC WL, BASIC, EN 16931 und EXTENDED.
Der [FNFE-MPE-Release v1.4.0.04](https://github.com/fnfempe/France_RFE/tree/97ba0f3d4ef2abed5780e9490d5c3a2be832ab1d/FNFE_RFE_INVOICE/Factur-X)
enthält XSD, generisches Schematron/XSLT und lokale CodeDB für BASIC WL,
EN 16931 und EXTENDED auf Basis Factur-X 1.09.2. Nationale FR-CTC-Regeln
sind davon zu trennen. MINIMUM und BASIC sind in genau diesem
öffentlichen Releasebaum nicht enthalten. Die vollständigen offiziellen
FeRD/FNFE-Infopakete sind über Anbieterformulare erhältlich; es wurden
keine Daten dorthin übermittelt und keine weitergabegebundenen Dateien
ins Repo kopiert. Das [neu publizierte FeRD-2.6-Paket](https://www.ferd-net.de/aktuelles-veranstaltungen/aktuelles/news/zugferd-26-neues-release-bringt-die-e-rechnung-weiter-voran)
tritt am 04.01.2027 in Kraft und ist kein stiller Ersatz für 2.5.2.

| Baustein | Nachweis | Vor Aktivierung offen |
|---|---|---|
| PDF/A-3b | signierter veraPDF-Baustein mit Positiv- und Negativkorpus | vollständige Abhängigkeitsprüfung, zulässige PDF/A-3-Level, isolierte Windows-Ausführung |
| Struktur/XMP/Anhang | Viewer extrahiert XML im begrenzten Prozess; PDF/A-Probe ist separat | deklarierte Variante, Profil, Metadaten und Anhang gegen das offizielle Hybriddokument-Regelwerk prüfen |
| BASIC WL, EN 16931, EXTENDED | offizielle Artefaktquellen nachgewiesen | genau gepinnter lokaler Regelpfad, Testkorpus je Profil und reproduzierbare Regression |
| MINIMUM, BASIC | offizielle vollständige Ausgabe bekannt | Originalartefakte inkl. Rechte, Hashes und geprüfter Laufzeit beziehen |
| Endstatus im Viewer | kein ungeprüftes „Gültig“ | „gültig“ erst wenn alle erforderlichen Teilprüfungen für dasselbe Dokument erfolgreich vollständig waren |

PDF/A-Konformität prüft nicht die inhaltliche Gleichheit zwischen sichtbarer PDF
und XML. Der Nachweis bescheinigt weder Echtheit noch Zahlung, Umsatzsteuer oder
Vorsteuer. Keine automatische Eingangsprüfung (#38) bis #34 erfüllt ist.

## Referenzlauf mit drei Hybridprofilen

Der GitHub-Quellarchivabruf **nach Commit** `97ba0f3d4ef2abed5780e9490d5c3a2be832ab1d`
(kein beweglicher Branch) hat SHA-256 `8728ce11486d4aa6db24c6fd653ba0c655f0fc47f8d6f69b065f2922cc595467`.
Das Repository stellt eine [Apache-2.0-Lizenz](https://github.com/fnfempe/France_RFE/blob/97ba0f3d4ef2abed5780e9490d5c3a2be832ab1d/LICENSE) bereit.
Muster und Regeldateien werden nur im lokalen Test eingesetzt und nicht mitgeliefert.
Getestet mit Java 21, veraPDF 1.30.4 und dem Saxon-HE-12.9 aus dem gepinnten KoSIT-1.6.3-Standalone-JAR:

| Publisher-Testfall | PDF/A-3b | Original-XSD | Original-Schematron |
|---|---|---|---|
| BASIC WL `Facture_F20260023-LE_FOURNISSEUR-POUR-LE_CLIENT_BASICWL_FX.pdf` | konform | akzeptiert | keine fehlgeschlagenen Assertions |
| EN 16931 `UC13_AUTOF202600028_EN16931_FX.pdf` | konform | akzeptiert | keine fehlgeschlagenen Assertions |
| EXTENDED `UC10_F202600004_MULTI-VENDEUR_EXTENDED_FX.pdf` | konform | akzeptiert | keine fehlgeschlagenen Assertions |
| EN 16931, abgetrennte XML-Testkopie mit absichtlich falscher Gesamtsumme | PDF unverändert / nicht erneut Teil dieses Tests | akzeptiert | `BR-CO-16` fehlgeschlagen |

Reproduzieren mit Java 21, vertrauenswürdig installiertem Poppler, dem oben
geprüften CLI-JAR, dem bekannten KoSIT-JAR und exakt diesem Publisher-Quellarchiv:

```sh
python3 outlook/classic/scripts/probe_facturx_reference.py \
  --java /usr/bin/java --pdfdetach /usr/bin/pdfdetach \
  --vera-jar ./bin/cli-1.30.4.jar --kosit-jar ./validator-1.6.3-standalone.jar \
  --fnfe-zip ./France_RFE-97ba0f3d4ef2abed5780e9490d5c3a2be832ab1d.zip
```

Das sind nachgewiesene Einzelprüfungen, **kein** Nachweis aller Prüfszenarien
oder der vollständigen Hybrid-Metadatenregeln. Phive-Regelartefakte für alle fünf
2.5.2-Profile sind ein Prüfkandidat, kein ungeprüfter Ersatz: Regelanzahl allein
belegt weder identische Tests noch identische Semantik. Kein Tausch in die Laufzeit.
