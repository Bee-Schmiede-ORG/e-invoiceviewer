using System;

namespace EInvoiceViewer.OutlookClassic {
    // German display labels based on official UN/ECE, CEN EN 16931 and CEF code lists.
    // Display-only lookup helpers; strictly C# 5 compatible.
    internal static class InvoiceCodeLists {
        private static string Clean(string value) {
            return value == null ? "" : value.Trim();
        }

        internal static string DocumentType(string code, bool isCreditNote) {
            string c = Clean(code);
            switch (c) {
                case "71": return "Anforderung zur Zahlung";
                case "80": return "Belastungsanzeige (Waren/Dienstleistungen)";
                case "81": return "Gutschrift (Waren/Dienstleistungen)";
                case "82": return "Abrechnung für gemessene Leistungen";
                case "83": return "Gutschrift für Finanzberichtigung";
                case "84": return "Belastungsanzeige für Finanzberichtigung";
                case "102": return "Steuerbenachrichtigung";
                case "130": return "Rechnungsdatenblatt";
                case "202": return "Direkte Zahlungsbewertung";
                case "203": return "Vorläufige Zahlungsbewertung";
                case "204": return "Zahlungsbewertung";
                case "211": return "Zwischenantrag auf Zahlung";
                case "218": return "Schlussantrag auf Zahlung bei Vertragsende";
                case "219": return "Zahlungsantrag für abgeschlossene Einheiten";
                case "261": return "Eigenrechnung (Selbstfakturierung)";
                case "262": return "Sammelgutschrift (Selbstfakturierung)";
                case "295": return "Preisabweichungsrechnung";
                case "296": return "Gutschrift für Preisabweichung";
                case "308": return "Delkredere-Rechnung";
                case "325": return "Pro-forma-Rechnung";
                case "326": return "Teilrechnung";
                case "331": return "Handelsrechnung mit Packliste";
                case "380": return "Rechnung";
                case "381": return "Gutschrift";
                case "382": return "Provisionsabrechnung";
                case "383": return "Belastungsanzeige";
                case "384": return "Korrekturrechnung";
                case "385": return "Sammelrechnung";
                case "386": return "Vorauszahlungsrechnung";
                case "387": return "Mietrechnung";
                case "388": return "Steuerrechnung";
                case "389": return "Gutschrift (Selbstfakturierung)";
                case "390": return "Delkredere-Rechnung";
                case "393": return "Faktorierte Rechnung";
                case "394": return "Leasingrechnung";
                case "395": return "Konsignationsrechnung";
                case "396": return "Faktorierte Gutschrift";
                case "420": return "Gutschrift für optische Zeichenerkennung";
                case "456": return "Belastungsanzeige";
                case "457": return "Rückbelastung";
                case "458": return "Storno der Rückbelastung";
                case "527": return "Selbstfakturierte Belastungsanzeige";
                case "532": return "Speditionsgutschrift";
                case "553": return "Speditionsrechnung über Abweichungen";
                case "575": return "Rechnung des Versicherers";
                case "623": return "Speditionsrechnung";
                case "633": return "Hafenrechnung";
                case "751": return "Rechnungsinformation";
                case "780": return "Frachtrechnung";
                case "817": return "Anspruch auf Zahlung";
                case "875": return "Teilbaurechnung";
                case "876": return "Abschlagsrechnung (Bau)";
                case "877": return "Schlussrechnung (Bau)";
                case "935": return "Zollrechnung";
                default: return isCreditNote ? "Gutschrift" : "Rechnung";
            }
        }

        internal static string Unit(string code) {
            string c = Clean(code);
            if (c.Length == 0) return "";
            switch (c.ToUpperInvariant()) {
                case "C62":
                case "H87":
                case "PCE":
                case "EA": return "Stk.";
                case "HUR": return "Std.";
                case "MIN": return "Min.";
                case "SEC": return "Sek.";
                case "DAY": return "Tage";
                case "WEE": return "Wo.";
                case "MON": return "Mon.";
                case "QAN": return "Quartal";
                case "ANN": return "Jahr";
                case "LH": return "Arbeitsstd.";
                case "E49": return "Arbeitstag";
                case "E48": return "Dienstl.-Einh.";
                case "E50": return "Buchungseinh.";
                case "E51": return "Auftrag";
                case "ACT": return "Vorgang";
                case "LS":
                case "XPP": return "Psch.";
                case "KGM": return "kg";
                case "GRM": return "g";
                case "MGM": return "mg";
                case "TNE": return "t";
                case "DTN": return "dt";
                case "LBR": return "lb";
                case "ONZ": return "oz";
                case "MTR": return "m";
                case "MMT": return "mm";
                case "CMT": return "cm";
                case "DMT": return "dm";
                case "KMT": return "km";
                case "INH": return "Zoll";
                case "FOT": return "ft";
                case "YRD": return "yd";
                case "NMI": return "sm";
                case "MTK": return "m²";
                case "MMK": return "mm²";
                case "CMK": return "cm²";
                case "KMK": return "km²";
                case "HAR": return "ha";
                case "ARE": return "a";
                case "LTR": return "l";
                case "MLT": return "ml";
                case "CLT": return "cl";
                case "DLT": return "dl";
                case "HLT": return "hl";
                case "MTQ": return "m³";
                case "DMQ": return "dm³";
                case "CMQ": return "cm³";
                case "MMQ": return "mm³";
                case "PR": return "Paar";
                case "SET": return "Satz";
                case "DZN": return "Dtz.";
                case "PK":
                case "XPK": return "Pack.";
                case "PA":
                case "XPA": return "Pck.";
                case "BX":
                case "XBX": return "Kt.";
                case "CT":
                case "XCT": return "Karton";
                case "BG":
                case "XBG": return "Beutel";
                case "RO":
                case "XRO":
                case "RL": return "Rolle";
                case "SA":
                case "XSA": return "Sack";
                case "BO":
                case "XBO": return "Fl.";
                case "CA":
                case "XCA": return "Dose";
                case "DR":
                case "XDR": return "Fass";
                case "TU":
                case "XTU": return "Tube";
                case "ST":
                case "XST": return "Blatt";
                case "PX":
                case "XPX":
                case "PF": return "Pal.";
                case "IE": return "Pers.";
                case "KWH": return "kWh";
                case "MWH": return "MWh";
                case "WHR": return "Wh";
                case "KWT": return "kW";
                case "WTT": return "W";
                case "VLT": return "V";
                case "AMP": return "A";
                case "HTZ": return "Hz";
                case "CEL": return "°C";
                case "BAR": return "bar";
                case "P1": return "%";
                case "E34": return "GB";
                case "E35": return "TB";
                case "4L": return "MB";
                case "AD": return "Byte";
                case "XUN": return "Einheit";
                case "ZZ": return "Vereinb. Einh.";
                default: return c;
            }
        }

        internal static string PaymentMeans(string code) {
            string c = Clean(code);
            switch (c) {
                case "1": return "Nicht definiert (1)";
                case "2": return "Automatisierte Verrechnung (2)";
                case "3": return "Automatisierte Lastschrift (3)";
                case "10": return "Bar (10)";
                case "20": return "Scheck (20)";
                case "21": return "Bankwechsel (21)";
                case "23": return "Bankbestätigter Scheck (23)";
                case "25": return "Bestätigter Scheck (25)";
                case "30": return "Überweisung (30)";
                case "31": return "Lastschrift (Bank) (31)";
                case "42": return "Zahlung auf Bankkonto (42)";
                case "48": return "Kartenzahlung (48)";
                case "49": return "Lastschrift (49)";
                case "54": return "Kreditkarte (54)";
                case "55": return "Debitkarte (55)";
                case "57": return "Dauerauftrag (57)";
                case "58": return "SEPA-Überweisung (58)";
                case "59": return "SEPA-Lastschrift (59)";
                case "60": return "Eigenwechsel (60)";
                case "68": return "Online-Zahlungsdienst (68)";
                case "70": return "Gezogener Wechsel (70)";
                case "91": return "Nicht übertragbarer Wechsel (91)";
                case "92": return "Nicht übertragbarer lokaler Scheck (92)";
                case "93": return "Referenzgiro (93)";
                case "94": return "Dringendes Giro (94)";
                case "95": return "Freiform-Giro (95)";
                case "96": return "Gewünschte Zahlungsmethode (96)";
                case "97": return "Verrechnung (97)";
                case "ZZZ": return "Gegenseitig vereinbart (ZZZ)";
                default: return c;
            }
        }

        internal static string VatCategory(string code) {
            string c = Clean(code);
            if (c.Length == 0) return "";
            switch (c.ToUpperInvariant()) {
                case "S": return "Normalsatz (S)";
                case "Z": return "Nullsatz (Z)";
                case "E": return "Steuerbefreit (E)";
                case "AE": return "Umkehrung der Steuerschuldnerschaft / Reverse Charge (AE)";
                case "K": return "Innergemeinschaftliche Lieferung (K)";
                case "G": return "Steuerfreie Ausfuhrlieferung (G)";
                case "O": return "Nicht steuerbar (O)";
                case "L": return "IGIC – Kanarische Inseln (L)";
                case "M": return "IPSI – Ceuta und Melilla (M)";
                default: return c;
            }
        }

        internal static string VatExemptionReason(string code) {
            string c = Clean(code);
            if (c.Length == 0) return "";
            switch (c.ToUpperInvariant()) {
                case "VATEX-EU-79-C": return "Steuerbefreit gem. Art. 79 lit. c MwStSystRL (durchlaufende Posten)";
                case "VATEX-EU-132": return "Steuerbefreit gem. Art. 132 MwStSystRL (gemeinnützige Tätigkeiten)";
                case "VATEX-EU-132-1A": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. a MwStSystRL (öffentliche Postdienste)";
                case "VATEX-EU-132-1B": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. b MwStSystRL (Krankenhaus-/Heilbehandlung)";
                case "VATEX-EU-132-1C": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. c MwStSystRL (Heilbehandlungen)";
                case "VATEX-EU-132-1D": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. d MwStSystRL (menschliche Organe/Blut/Milch)";
                case "VATEX-EU-132-1E": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. e MwStSystRL (Zahntechniker/Zahnersatz)";
                case "VATEX-EU-132-1F": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. f MwStSystRL (selbständige Zusammenschlüsse)";
                case "VATEX-EU-132-1G": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. g MwStSystRL (Sozialfürsorge)";
                case "VATEX-EU-132-1H": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. h MwStSystRL (Kinder-/Jugendschutz)";
                case "VATEX-EU-132-1I": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. i MwStSystRL (Bildung/Erziehung)";
                case "VATEX-EU-132-1J": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. j MwStSystRL (Privatunterricht)";
                case "VATEX-EU-132-1K": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. k MwStSystRL (Personalgestellung religiöser Einrichtungen)";
                case "VATEX-EU-132-1L": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. l MwStSystRL (gemeinnützige Vereinigungen)";
                case "VATEX-EU-132-1M": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. m MwStSystRL (Sport/Körperertüchtigung)";
                case "VATEX-EU-132-1N": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. n MwStSystRL (kulturelle Dienstleistungen)";
                case "VATEX-EU-132-1O": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. o MwStSystRL (Spendenveranstaltungen)";
                case "VATEX-EU-132-1P": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. p MwStSystRL (Krankentransport)";
                case "VATEX-EU-132-1Q": return "Steuerbefreit gem. Art. 132 Abs. 1 lit. q MwStSystRL (öffentlich-rechtlicher Rundfunk)";
                case "VATEX-EU-143": return "Steuerbefreite Einfuhr gem. Art. 143 MwStSystRL";
                case "VATEX-EU-143-1A": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. a MwStSystRL";
                case "VATEX-EU-143-1B": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. b MwStSystRL";
                case "VATEX-EU-143-1C": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. c MwStSystRL";
                case "VATEX-EU-143-1D": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. d MwStSystRL (innergem. Weiterlieferung)";
                case "VATEX-EU-143-1E": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. e MwStSystRL (Wiedereinfuhr)";
                case "VATEX-EU-143-1F": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. f MwStSystRL (diplomatische Vorrechte)";
                case "VATEX-EU-143-1FA": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. fa MwStSystRL (internationale Einrichtungen)";
                case "VATEX-EU-143-1G": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. g MwStSystRL (internationale Organisationen)";
                case "VATEX-EU-143-1H": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. h MwStSystRL (NATO)";
                case "VATEX-EU-143-1I": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. i MwStSystRL (Streitkräfte)";
                case "VATEX-EU-143-1J": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. j MwStSystRL (Zentralbanken Gold)";
                case "VATEX-EU-143-1K": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. k MwStSystRL (Gas/Strom/Wärme/Kälte)";
                case "VATEX-EU-143-1L": return "Steuerbefreite Einfuhr gem. Art. 143 Abs. 1 lit. l MwStSystRL (Seefischerei)";
                case "VATEX-EU-148": return "Steuerbefreit gem. Art. 148 MwStSystRL (Seeschiffe und Luftfahrzeuge)";
                case "VATEX-EU-148-A": return "Steuerbefreit gem. Art. 148 lit. a MwStSystRL (Seeschiffversorgung)";
                case "VATEX-EU-148-B": return "Steuerbefreit gem. Art. 148 lit. b MwStSystRL (Seeschiffausrüstung)";
                case "VATEX-EU-148-C": return "Steuerbefreit gem. Art. 148 lit. c MwStSystRL (Seeschiffleistungen)";
                case "VATEX-EU-148-D": return "Steuerbefreit gem. Art. 148 lit. d MwStSystRL (Seeschiffbedarf)";
                case "VATEX-EU-148-E": return "Steuerbefreit gem. Art. 148 lit. e MwStSystRL (Luftfahrzeugversorgung)";
                case "VATEX-EU-148-F": return "Steuerbefreit gem. Art. 148 lit. f MwStSystRL (Luftfahrzeugausrüstung)";
                case "VATEX-EU-148-G": return "Steuerbefreit gem. Art. 148 lit. g MwStSystRL (Luftfahrzeugleistungen)";
                case "VATEX-EU-151": return "Steuerbefreit gem. Art. 151 MwStSystRL (diplomatische/internationale Einrichtungen)";
                case "VATEX-EU-151-1A": return "Steuerbefreit gem. Art. 151 Abs. 1 lit. a MwStSystRL (diplomatische/konsularische Beziehungen)";
                case "VATEX-EU-151-1AA": return "Steuerbefreit gem. Art. 151 Abs. 1 lit. aa MwStSystRL (EU-Einrichtungen)";
                case "VATEX-EU-151-1B": return "Steuerbefreit gem. Art. 151 Abs. 1 lit. b MwStSystRL (internationale Einrichtungen)";
                case "VATEX-EU-151-1C": return "Steuerbefreit gem. Art. 151 Abs. 1 lit. c MwStSystRL (NATO-Streitkräfte)";
                case "VATEX-EU-151-1D": return "Steuerbefreit gem. Art. 151 Abs. 1 lit. d MwStSystRL (Streitkräfte anderer Staaten)";
                case "VATEX-EU-151-1E": return "Steuerbefreit gem. Art. 151 Abs. 1 lit. e MwStSystRL (internationale Vereinbarungen)";
                case "VATEX-EU-309": return "Sonderregelung für Reisebüros gem. Art. 309 MwStSystRL";
                case "VATEX-EU-AE": return "Umkehrung der Steuerschuldnerschaft (Reverse Charge)";
                case "VATEX-EU-D": return "Differenzbesteuerung – Reiseleistungen";
                case "VATEX-EU-F": return "Differenzbesteuerung – Gebrauchtgegenstände";
                case "VATEX-EU-G": return "Steuerfreie Ausfuhrlieferung";
                case "VATEX-EU-I": return "Differenzbesteuerung – Kunstgegenstände";
                case "VATEX-EU-IC": return "Steuerfreie innergemeinschaftliche Lieferung";
                case "VATEX-EU-J": return "Differenzbesteuerung – Sammlungsstücke und Antiquitäten";
                case "VATEX-EU-O": return "Nicht steuerbar (außerhalb des Anwendungsbereichs)";
                default: return c;
            }
        }

        internal static string AllowanceReason(string code) {
            string c = Clean(code);
            switch (c) {
                case "41": return "Bonus für vorzeitige Leistung";
                case "42": return "Bonus";
                case "60": return "Herstellerrabatt";
                case "62": return "Aufgrund militärischer Spezifikation";
                case "63": return "Aufgrund Arbeitsunfall";
                case "64": return "Sondervereinbarung";
                case "65": return "Produktionsfehler-Nachlass";
                case "66": return "Neukundenrabatt";
                case "67": return "Muster-Rabatt";
                case "68": return "Auslaufartikel-Rabatt";
                case "70": return "Incoterm-Abschlag";
                case "71": return "Schwellenwert-Abschlag";
                case "88": return "Materialabschlag";
                case "95": return "Rabatt";
                case "100": return "Sonderrabatt";
                case "102": return "Pauschalpreis-Nachlass";
                case "103": return "Vorübergehender Abschlag";
                case "104": return "Standardabschlag";
                case "105": return "Jahresbonus";
                default: return c;
            }
        }

        internal static string ChargeReason(string code) {
            string c = Clean(code);
            if (c.Length == 0) return "";
            switch (c.ToUpperInvariant()) {
                case "AA": return "Werbung";
                case "AAA": return "Telekommunikation";
                case "AAC": return "Technischer Support";
                case "AAD": return "Fracht (Vorschuss)";
                case "AAE": return "Prüfung / Test";
                case "AAF": return "Sonstiger Zuschlag";
                case "AAH": return "Zusatzverarbeitung";
                case "AAI": return "Zusatzarbeiten";
                case "AAJ": return "Zusatzteile";
                case "AAK": return "Aufpreis";
                case "AAO": return "Luftfracht";
                case "AAT": return "Eilzuschlag";
                case "AAY": return "Umschlag";
                case "ABK": return "Eilbearbeitung";
                case "ABL": return "Verpackung";
                case "ABZ": return "Verschiedene Kosten";
                case "AC": return "Frachtkosten";
                case "ADK": return "Reinigung";
                case "ADR": return "Andere Leistungen";
                case "ADT": return "Abholung";
                case "AEK": return "Gefahrgut";
                case "AEO": return "Sammelgut";
                case "AEP": return "Anlieferung";
                case "AEQ": return "Anlageninstallation";
                case "AER": return "Entsorgung";
                case "AEX": return "Kranarbeiten";
                case "AEY": return "Montage";
                case "AJ": return "Anpassung";
                case "AU": return "Auf-/Abladen";
                case "CA": return "Katalogisierung";
                case "CAB": return "Stornierungsgebühr";
                case "CAD": return "Bescheinigung";
                case "CAF": return "Reinigung / Wartung";
                case "CAG": return "Verwaltungsgebühr";
                case "CG": return "Reinigung";
                case "CS": return "Zollabfertigung";
                case "CT": return "Containergebühr";
                case "DAB": return "Bearbeitungsgebühr";
                case "DAC": return "Wiedereinlagerung";
                case "DAD": return "Verzögerungsgebühr";
                case "DL": return "Lieferkosten";
                case "EG": return "Gravur";
                case "EP": return "Eilversand";
                case "ER": return "Ersatzteil";
                case "FAA": return "Überführung";
                case "FAB": return "Ausfuhrzoll";
                case "FAC": return "Frachtversicherung";
                case "FC": return "Fracht";
                case "FI": return "Finanzierung";
                case "HD": return "Handhabung";
                case "ID": return "Inspektion";
                case "IN": return "Versicherung";
                case "IS": return "Installation";
                case "LA": return "Etikettierung";
                case "LAA": return "Lagerkosten";
                case "LAB": return "Prüfgebühr";
                case "LF": return "Verladung";
                case "MAE": return "Wartung";
                case "MI": return "Mindermengenzuschlag";
                case "ML": return "Material";
                case "PC": return "Verpackung";
                case "PL": return "Palettierung";
                case "RAB": return "Miete";
                case "RF": return "Rücksendung";
                case "RH": return "Umschlag";
                case "SAA": return "Versand und Bearbeitung";
                case "SAD": return "Sonderverpackung";
                case "SAE": return "Sonderleistung";
                case "SC": return "Aufschlag";
                case "SH": return "Versand";
                case "SM": return "Kleinmenge";
                case "ST": return "Lagerung";
                case "SU": return "Einrichtung / Setup";
                case "TAB": return "Werkzeugkosten";
                case "TAE": return "Transport";
                case "TC": return "Verzollung";
                case "TT": return "Transport";
                case "TV": return "Reisekosten";
                case "TX": return "Steuer / Abgabe";
                case "WH": return "Lagerhaltung";
                case "YY": return "Zuschlag";
                case "ZZZ": return "Gegenseitig vereinbart";
                default: return c;
            }
        }

        internal static string ElectronicAddressScheme(string scheme) {
            string s = Clean(scheme);
            if (s.Length == 0) return "";
            switch (s.ToUpperInvariant()) {
                case "0002": return "SIRENE (FR)";
                case "0007": return "Organisationsnummer (SE)";
                case "0009": return "SIRET (FR)";
                case "0037": return "LY-tunnus (FI)";
                case "0060": return "DUNS";
                case "0088": return "GLN";
                case "0096": return "CVR / P-nummer (DK)";
                case "0097": return "FTI (IT)";
                case "0106": return "KvK (NL)";
                case "0130": return "Europäische Kommission";
                case "0135": return "SIA (IT)";
                case "0142": return "SECETI (IT)";
                case "0151": return "ABN (AU)";
                case "0183": return "UID (CH)";
                case "0184": return "DIGSTORG (DK)";
                case "0188": return "Corporate Number (JP)";
                case "0190": return "OIN (NL)";
                case "0191": return "Registrikood (EE)";
                case "0192": return "Organisasjonsnummer (NO)";
                case "0193": return "UBL.BE";
                case "0195": return "UEN (SG)";
                case "0196": return "Kennitala (IS)";
                case "0198": return "ERSTORG (DK)";
                case "0199": return "LEI";
                case "0200": return "Legal Entity Code (LT)";
                case "0201": return "Codice Univoco Ufficio (IT)";
                case "0204": return "Leitweg-ID (DE)";
                case "0208": return "KBO/BCE (BE)";
                case "0209": return "GS1";
                case "0210": return "Codice Fiscale (IT)";
                case "0211": return "Partita IVA (IT)";
                case "0212": return "Finnish Organization Identifier";
                case "0213": return "Finnish Organization VAT";
                case "0215": return "Net service ID (FI)";
                case "0216": return "OVTcode (FI)";
                case "0221": return "Qualified Invoice Issuer (JP)";
                case "0230": return "National e-Invoicing Framework (MY)";
                case "9901": return "CVR (DK)";
                case "9910": return "USt-IdNr. (HU)";
                case "9913": return "Business Registers Network";
                case "9914": return "UID (AT)";
                case "9915": return "Österreichische Verwaltung (AT)";
                case "9918": return "IBAN";
                case "9919": return "Firmenbuchnummer (AT)";
                case "9920": return "Agencia Tributaria (ES)";
                case "9922": return "USt-IdNr. (AD)";
                case "9923": return "USt-IdNr. (AL)";
                case "9924": return "USt-IdNr. (BA)";
                case "9925": return "USt-IdNr. (BE)";
                case "9926": return "USt-IdNr. (BG)";
                case "9927": return "UID/MWST (CH)";
                case "9928": return "USt-IdNr. (CY)";
                case "9929": return "USt-IdNr. (CZ)";
                case "9930": return "USt-IdNr. (DE)";
                case "9931": return "USt-IdNr. (EE)";
                case "9932": return "USt-IdNr. (GB)";
                case "9933": return "USt-IdNr. (GR)";
                case "9934": return "USt-IdNr. (HR)";
                case "9935": return "USt-IdNr. (IE)";
                case "9936": return "MWST (LI)";
                case "9937": return "USt-IdNr. (LT)";
                case "9938": return "USt-IdNr. (LU)";
                case "9939": return "USt-IdNr. (LV)";
                case "9940": return "USt-IdNr. (MC)";
                case "9941": return "USt-IdNr. (ME)";
                case "9942": return "USt-IdNr. (MK)";
                case "9943": return "USt-IdNr. (MT)";
                case "9944": return "USt-IdNr. (NL)";
                case "9945": return "USt-IdNr. (PL)";
                case "9946": return "USt-IdNr. (PT)";
                case "9947": return "USt-IdNr. (RO)";
                case "9948": return "USt-IdNr. (RS)";
                case "9949": return "USt-IdNr. (SI)";
                case "9950": return "USt-IdNr. (SK)";
                case "9951": return "USt-IdNr. (SM)";
                case "9952": return "USt-IdNr. (TR)";
                case "9953": return "USt-IdNr. (VA)";
                case "9957": return "USt-IdNr. (FR)";
                case "9959": return "EIN (US)";
                case "EM": return "E-Mail";
                default: return s;
            }
        }

        internal static string Country(string iso2) {
            string c = Clean(iso2);
            if (c.Length == 0) return "";
            switch (c.ToUpperInvariant()) {
                case "DE": return "Deutschland";
                case "AT": return "Österreich";
                case "CH": return "Schweiz";
                case "FR": return "Frankreich";
                case "NL": return "Niederlande";
                case "BE": return "Belgien";
                case "LU": return "Luxemburg";
                case "IT": return "Italien";
                case "ES": return "Spanien";
                case "PT": return "Portugal";
                case "PL": return "Polen";
                case "CZ": return "Tschechien";
                case "SK": return "Slowakei";
                case "HU": return "Ungarn";
                case "RO": return "Rumänien";
                case "BG": return "Bulgarien";
                case "HR": return "Kroatien";
                case "SI": return "Slowenien";
                case "DK": return "Dänemark";
                case "SE": return "Schweden";
                case "NO": return "Norwegen";
                case "FI": return "Finnland";
                case "IS": return "Island";
                case "IE": return "Irland";
                case "GB": return "Vereinigtes Königreich";
                case "XI": return "Nordirland";
                case "GR": return "Griechenland";
                case "CY": return "Zypern";
                case "MT": return "Malta";
                case "EE": return "Estland";
                case "LV": return "Lettland";
                case "LT": return "Litauen";
                case "LI": return "Liechtenstein";
                case "MC": return "Monaco";
                case "SM": return "San Marino";
                case "AD": return "Andorra";
                case "VA": return "Vatikanstadt";
                case "TR": return "Türkei";
                case "UA": return "Ukraine";
                case "RS": return "Serbien";
                case "BA": return "Bosnien und Herzegowina";
                case "ME": return "Montenegro";
                case "MK": return "Nordmazedonien";
                case "AL": return "Albanien";
                case "MD": return "Moldau";
                case "US": return "USA";
                case "CA": return "Kanada";
                case "MX": return "Mexiko";
                case "BR": return "Brasilien";
                case "AR": return "Argentinien";
                case "CL": return "Chile";
                case "CO": return "Kolumbien";
                case "AU": return "Australien";
                case "NZ": return "Neuseeland";
                case "JP": return "Japan";
                case "CN": return "China";
                case "KR": return "Südkorea";
                case "IN": return "Indien";
                case "SG": return "Singapur";
                case "HK": return "Hongkong";
                case "TW": return "Taiwan";
                case "TH": return "Thailand";
                case "MY": return "Malaysia";
                case "ID": return "Indonesien";
                case "VN": return "Vietnam";
                case "PH": return "Philippinen";
                case "IL": return "Israel";
                case "AE": return "Vereinigte Arabische Emirate";
                case "SA": return "Saudi-Arabien";
                case "ZA": return "Südafrika";
                case "EG": return "Ägypten";
                case "MA": return "Marokko";
                default: return c;
            }
        }

        internal static string ProfileLabel(string specificationId) {
            string s = Clean(specificationId);
            if (s.Length == 0) return "";
            string lower = s.ToLowerInvariant();
            if (lower.Contains("xrechnung_3.0"))
                return lower.Contains("#extension#") ? "XRechnung 3.0 (Erweiterung)" : "XRechnung 3.0";
            if (lower.Contains("xrechnung_2.3")) return "XRechnung 2.3";
            if (lower.Contains("xrechnung_2.2")) return "XRechnung 2.2";
            if (lower.Contains("xrechnung_2.1")) return "XRechnung 2.1";
            if (lower.Contains("xrechnung_2.0")) return "XRechnung 2.0";
            if (lower.Contains("xrechnung_1.2")) return "XRechnung 1.2";
            if (lower.Contains("urn:xeinkauf.de:kosit:xrechnung_")) return "XRechnung";
            if (lower == "urn:factur-x.eu:1p0:minimum") return "Factur-X / ZUGFeRD MINIMUM";
            if (lower == "urn:factur-x.eu:1p0:basicwl") return "Factur-X / ZUGFeRD BASIC WL";
            if (lower.Contains("urn:factur-x.eu:1p0:basic")) return "Factur-X / ZUGFeRD BASIC";
            if (lower.Contains("urn:factur-x.eu:1p0:extended")) return "Factur-X / ZUGFeRD EXTENDED";
            if (lower == "urn:zugferd.de:2p0:minimum") return "ZUGFeRD 2.0 MINIMUM";
            if (lower == "urn:zugferd.de:2p0:basicwl") return "ZUGFeRD 2.0 BASIC WL";
            if (lower.Contains("urn:zugferd.de:2p0:basic")) return "ZUGFeRD 2.0 BASIC";
            if (lower.Contains("urn:zugferd.de:2p0:extended")) return "ZUGFeRD 2.0 EXTENDED";
            if (lower.StartsWith("urn:ferd:crossindustrydocument:invoice:1p0")) return "ZUGFeRD 1.0";
            if (lower.Contains("urn:fdc:peppol.eu:2017:poacc:billing:3.0")) return "Peppol BIS Billing 3.0";
            if (lower == "urn:cen.eu:en16931:2017") return "EN 16931 (Kernprofil)";
            return s;
        }
    }
}
