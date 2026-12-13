# Änderungen an Belegvisier

## Belegvisier 1.5.1 (unveröffentlicht)

- Neuer Produktname in Outlook, Viewer, Einrichtung und Prüfberichten. Eigenes Icon im BEE-SCHMIEDE-Stil.
- Unveränderte Installationsidentität, Speicherpfade, Einstellungen und Update-Vertrag. Originalrechnungen und neutrale Exporte unverändert.

Sicheres Aufräumen eigener Update-Dateien, verlässliche Fehleranzeige bei Setup und Schutz fremder Verzeichnisse. Keine neuen Funktionen. [Nachweise und Blocker](docs/VIEWER-150-ABNAHME.md#belegvisier-151-unveröffentlicht).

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
