# Offline-XML-Prüfworker für ZUGFeRD 2.5.2 (#24)

Der Worker `outlook/classic/validators/HybridXmlCheck.java` prüft
ausschließlich die bereits extrahierte CII/XML-Anlage. Sein positives
Ergebnis ist **keine** Aussage zum PDF/A-Container, dem XMP, der
Anhangsbeziehung, zur sichtbaren Rechnung oder zur rechtlichen Gültigkeit.

## Lokale, explizite Bereitstellung

- Referenz: [offizielle FeRD-ZUGFeRD-2.5.2-DE-Ausgabe](https://www.ferd-net.de/publikationen-produkte/publikationen/detailseite/zugferd-252-deutsch),
  SHA-256 `4d35c28b486de495b9db58581b1e5b5e38eeaf83b409e813bd8fe1ace7f7d72e`.
  Der Nutzer/Betreiber bezieht das Infopaket selbst. Das unveränderte ZIP
  wird nicht mitgeliefert, nicht hochgeladen und nicht automatisch bezogen.
- Wiederverwendete Laufzeit: [KoSIT Validator 1.6.3 Standalone mit Saxon-HE](https://github.com/itplr-kosit/validator/releases/tag/v1.6.3),
  SHA-256 `799e64befca97d4080e03608c80b85dd5a5ecc5f4ae4f35d1116ec2855b9a7c9`.
  Aufruf über eine vertrauenswürdig installierte, gepflegte lokale JDK-21-Version.
- Java-Helfer als eigener Quelltext, SHA-256
  `9d28afc7b1ab40b5fb4af3d7b8733d6ca0d0683b82142a55666653840de31d1e`.
  Anwendung muss Helfer, JDK und JAR vor Start kontrollieren. Aufruf nur mit
  lokalen festen Pfaden, privat gesicherten temporären Dateien, festen
  Zeit-/Speichergrenzen und bestätigter Netzisolation. Keine fremden
  Java-Startoptionen oder Suche im Benutzer-PATH.

## Vertrag des Workers

```text
java -Xmx208m -Djava.awt.headless=true -Djavax.xml.accessExternalDTD= -Djavax.xml.accessExternalSchema= -Djavax.xml.accessExternalStylesheet= -cp <pinned-kosit.jar> HybridXmlCheck.java <ferd-252-de.zip> <input.xml> <new-result.xml>
```

Der Worker liest höchstens 4 MiB XML und höchstens 40 MiB ZIP. Er überprüft
die ZIP-Bytes vor dem Lesen ihrer Inhalte und akzeptiert pro erkanntem
Profil ausschließlich die vier Original-XSDs, das Original-XSLT und die
originale CodeDB. Es gibt keinen Rückfall auf andere Regelwerke. Das XML
hat keine DTD, XInclude-Elemente, XSL-Stylesheet-Anweisung, externe
Schemaangaben oder `xml:base`; XML-Decoder und XSLT-Laufzeit dürfen keine
nicht explizit erlaubten Quellen öffnen. Nur die festgelegten ZIP-internen
XSD-Nebenressourcen und die feste CodeDB sind auflösbar. SVRL-Ausgabegröße
und Anzahl der Findings sind getrennt begrenzt.

Erfolgreicher Prozessabschluss schreibt genau eine neue Ausgabe
`<hybridXmlResult status="valid|invalid|technical" profile="…" detail="…">`
mit optionalen `<finding rule="…" level="error|warning|info"/>`-Elementen.
Profile sind exakt `MINIMUM`, `BASIC WL`, `BASIC`, `EN16931` und
`EXTENDED`; bei unbekanntem Eingang kann der Wert leer sein. Positive
Entscheidungen benötigen `detail="schematron"` und müssen exakt zum
unabhängig ermittelten Dokumentprofil passen. `xsd` liefert eine formale
Strukturverletzung ohne nutzerbezogene Validator-Fehlertexte.
`xml_unreadable`, `external_hint`, `unknown_profile`,
`rules_unavailable_or_mismatched` und `engine_error` sind technische
Ergebnisse. Kein Berichtsinhalt und kein Exitcode allein bedeuten eine
vollständige Hybridkonformität. Der Bericht enthält bewusst keine
Nutzdaten der Rechnung und keine Roh-Validatorfehler.

## Geprüfte Fälle

Linux/JDK 21, exakte offizielle Werkzeuge und ZIP: alle fünf positiven
Hersteller-XML-Dateien akzeptiert; synthetisch veränderter Zahlbetrag
`BR-CO-16` fehlgeschlagen; synthetisch fehlendes Pflichtfeld XSD-Fehler;
unbekanntes Profil, harmloser nicht zugelassener Schemahinweis, fehlendes
oder falsches Paket und fehlerhaftes XML jeweils technisch nicht prüfbar.
Windows-Ausführung, Netz-/Prozessisolation und Outlook bleiben damit **nicht**
nachgewiesen. Zu Paketnachweisen und Veröffentlichung siehe [#24](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/24)
und [#34](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/issues/34).

```sh
python3 outlook/classic/scripts/test_hybrid_xml_sidecar.py \
  --java /usr/bin/java --kosit-jar ./validator-1.6.3-standalone.jar \
  --ferd-source ./ZUGFeRD-2.5.2-DE.zip --ferd-zip ./ZUGFeRD-2.5.2-rules.zip
```
