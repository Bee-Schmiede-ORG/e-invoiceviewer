# BEE-SCHMIEDE E-Rechnung 1.5.0: praktische Abnahme

**Entwurf, nicht freigegeben.** Nur synthetische Rechnungen und ein separates Outlook-Testprofil verwenden. Authenticode-Signatur fehlt; SHA-256 ersetzt keinen Herausgebernachweis. Windows- und Office-Sicherheitsrichtlinien nicht umgehen. Die Prüfung startet nur per ausdrücklicher Nutzeraktion.

1. Installer und Prüfsummendatei aus dem GitHub-Entwurf laden. SHA-256 mit `Get-FileHash .\viewer-1.5.0-setup.exe -Algorithm SHA256` vergleichen. Outlook Classic vollständig schließen. Offline installieren; .NET Framework 4.8 und Microsoft Edge WebView2 Evergreen müssen bereits vorhanden sein. Keine manuelle Java-Installation erforderlich.
2. Outlook Classic öffnen; Menüband und Prüfung separat auf 32- und 64-Bit abnehmen. Nur Mail wählen oder öffnen: keine Datei einlesen, keine Prüfung, keine Mail ändern. Erst nach Klick auf „Rechnung anzeigen“/„Rechnung prüfen“ erscheint das Ergebnis. Nach Wechsel der Mail darf kein veralteter Status erscheinen. #43 bleibt beim Menüband.
3. Synthetische XRechnung UBL, CII, ZUGFeRD, gewöhnliches PDF und Nicht-Rechnungsanhang testen. Auch eine Mail mit mehreren Rechnungen, Namenskollisionen, exakter XML-Dublette und einem defekten Anhang testen. Kein Anhang darf falsch zugeordnet oder unbemerkt übersprungen werden.
4. Normale und schmale Ansicht bei Windows-Skalierung 100 %, 125 % und 150 % prüfen: Menüband, Prüfbericht, PDF/XML-Gegenüberstellung, Dialoge, Hersteller/Programmsymbole und Setup. Bei ZUGFeRD bedeutet Gegenüberstellung keine automatische Inhaltsgleichheit.
5. Lokalen Standardordner und getrennten optionalen Übergabeordner nutzen, einen Namen belegen und erneut speichern. Original-SHA-256 erneut vergleichen; keine vorhandene Datei ersetzen. Übergabe an Belegschmiede nur mit unverändertem Original, ohne Kopplung.
6. Prüfung ohne Internet mit gültigen und ungültigen synthetischen Rechnungen wiederholen. In echter Outlook-Sitzung Netzwerkzugriffe der Viewer-Kindprozesse getrennt von Outlook-Grundverkehr aufzeichnen. Manuelle Updateprüfung separat erfassen. Formal „gültig“ ist kein Schadsoftware- oder Echtheitsnachweis.
7. Upgrade und Rückfall auf 1.4.0 sowie Deinstallation im Testprofil durchspielen. Danach Validierung mit dem vorherigen Regelstand prüfen und sicherstellen, dass Einstellungen und Mailanhänge nicht verändert wurden.

Abhängigkeiten und Entscheidung zur offiziellen KoSIT-Visualisierung: [VIEWER-150-DEPENDENCIES.md](VIEWER-150-DEPENDENCIES.md).
