# Änderungen an Belegvisier

## Belegvisier 1.5.2 (Draft-Kandidat, unveröffentlicht)

- **Ablage & Export (#64):** „Rechnung & Prüfbericht speichern“ sowie TXT-, CSV- und PDF-Berichtsexporte übernehmen den konfigurierten Standard-Ablageordner, das gewählte Namensschema und die sichere Kollisionsnummerierung `(2)` ohne stilles Überschreiben. Erweiterte Prüfung reservierter Windows-Gerätenamen und UTF-16-Surrogat-Schutz.
- **Validierung & Sicherheit:** ZUGFeRD-/Factur-X-Hybrid-PDFs im Profil `XRECHNUNG` werden vorab auf CII + XRechnung-3.0-Guideline-URN sowie auf das gematchte KoSIT-XRechnung-CII-Szenario geprüft; `xml:base` und `XInclude` werden abgelehnt; `ValidationOverview` ordnet `BR-DE-*` korrekt den `XRechnung-Zusatzregeln` zu. Der FeRD-XML-Worker liefert `svrl:text`/`@location` für die ersten 300 Befunde innerhalb eines 900-KiB-UTF-8-Budgets (`HelperSha` wird beim Build geprüft). Mehr deutsche Regelerklärungen und thread-sicherer `LastReport`-Cache („Prüfbericht“ ohne erneuten Java-Lauf, wird bei Fehler/Neulauf zurückgesetzt).
- **Rechnungsanzeige & Anlagen:** Erweiterte EN-16931-Felder (USt-IdNr./Steuernummer, Käuferreferenz/Leitweg-ID, Bestell-/Vertrags-/Projekt-/Lieferscheinreferenzen, Leistungsdatum/-zeitraum, Dokumenttyp, Mengeneinheiten, Positionsbeschreibungen, Zu-/Abschläge, Vorauszahlungen, Rundung, Steuerbefreiungsgrund, Zahlungsart-Klartext, Kontoinhaber/BIC/Mandat BT-89 korrigiert/Gläubiger-ID, gehärtete `#SKONTO#`-Rechenhilfe inkl. `#BASISBETRAG=`, „Zahlungsdaten kopieren“), fehlertolerante eingebettete Anlagen für UBL/CII (`BG-24`/`BT-125`) sowie verbesserte konservative PDF/XML-Zuordnung (inkl. Währungs- und Mehrwort-Lieferantenprüfung).
- **UI/UX (#66/#67/#43):** Aufgeräumte Toolbar mit „Mehr ▾“-Menü, separate untere Statusleiste, PDF-Vergleich mit Zoom (`Einpassen`, `75 %`–`200 %`) und Scrollbars, Standalone-„Datei öffnen …“ und abgesichertes Drag & Drop (kein UNC-Hover-Zugriff, Reparse-Prüfung, begrenztes Lesen, kein automatisches Prüfen) sowie dynamisches `getEnabled` (`GetNoteEnabled`, Fast-Exit bei leerem Cache) für die Menüband-Vermerkbuttons.
- **Wartung:** CI-Metadatenprüfung auf `Belegvisier` angepasst, Mustang 2.27.0 (`#73`) als nicht erforderlich für die Laufzeit bewertet, Dokumentation aktualisiert.
- **Prüfstand & Grenzen:** Unabhängiges Sicherheitsreview behoben und nachgetestet; lokale Build-/Testsuite und Defender-Scan ohne Befund ([Nachweise](docs/VIEWER-150-ABNAHME.md#belegvisier-152-unveröffentlichter-draft-kandidat)). Weiterhin offen: ZUGFeRD 2.6 / Factur-X 1.10 (manueller FeRD-Download), praktische Outlook-Classic-Abnahme W1–W7, Authenticode-Signatur und vollständiger Markenabgleich.

## Belegvisier 1.5.1 · 13.12.2026 (veröffentlicht)

- Neuer Produktname in Outlook, Viewer, Einrichtung und Prüfberichten. Eigenes Icon im BEE-SCHMIEDE-Stil.
- Unveränderte Installationsidentität, Speicherpfade, Einstellungen und Update-Vertrag. Originalrechnungen und neutrale Exporte unverändert.
- Bereinigtes ZUGFeRD-2.5.2-Laufzeitpaket (#71) mit den 30 benötigten Regeldateien und Lizenzhinweisen.

Sicheres Aufräumen eigener Update-Dateien, verlässliche Fehleranzeige bei Setup und Schutz fremder Verzeichnisse. Keine neuen Funktionen. [Paketnachweis](docs/FERD-71-PAKETLIZENZ.md) und [Abnahmehinweise](docs/VIEWER-150-ABNAHME.md#belegvisier-151-früherer-entwurf).

## 1.5.0 · 13.12.2026 (veröffentlicht)

Modernisierte Vorschau, Anhangsliste mit Einzelstatus und lokale, bytegleiche Originalablage. Lokale Prüfnachweise vorhanden; die [echte Outlook-Abnahme](docs/VIEWER-150-ABNAHME.md) steht aus. Der [veröffentlichte Installer](https://github.com/Bee-Schmiede-ORG/e-invoiceviewer/releases/tag/viewer-v1.5.0) bleibt unverändert.

---
# Novità

## 1.2.2 — 11 novembre 2026

- Corretta l’apertura delle fatture XML con istruzioni di elaborazione prima dell’elemento principale, come la dichiarazione del foglio di stile.

## 1.2.1 — revisione Thunderbird

- Interfaccia localizzata in italiano e inglese, con inglese predefinito.
- Il listener dei messaggi risponde soltanto alle richieste del visualizzatore.
- Rimosso il permesso `tabs`: apertura e gestione delle schede usano le operazioni di base.
- Rimosso `licenses/` dal pacchetto Thunderbird; attribuzione e link ufficiale AssoSoftware sono nelle preferenze.

## 1.2.0 — 16 ottobre 2026

- Apertura di fatture elettroniche italiane XML e P7M, anche da postacert.eml.
- Selezione tra più fatture nello stesso messaggio.
- Accesso ai PDF incorporati su richiesta; download degli altri allegati.
- Stampa della sola fattura selezionata con conservazione degli stili e dei riempimenti.
- Opzione per consentire fatture da qualsiasi mittente; filtro SdI attivo per impostazione predefinita.
- Isolamento dei visualizzatori e limiti sui contenuti.
- Icone, attribuzione e condizioni del foglio AssoSoftware, informativa sulla riservatezza.
- Collegamento al sito dell’autore per scoprire gli altri programmi.

La firma digitale e la certificazione PEC non vengono verificate; l’estensione non è un antivirus.

L’identificatore interno resta quello delle versioni di prova, per mantenere la continuità delle installazioni.
